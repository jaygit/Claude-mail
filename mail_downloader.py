#!/usr/bin/env python3
"""
Mail Downloader - Downloads emails from Gmail or Yahoo Mail via IMAP.

Usage:
    python mail_downloader.py --provider gmail
    python mail_downloader.py --provider yahoo
    python mail_downloader.py --provider gmail --criteria "FROM boss@example.com"
    python mail_downloader.py --provider yahoo --max-emails 10 --log-output file
"""

import argparse
import email
import imaplib
import logging
import os
import sys
from datetime import datetime
from pathlib import Path

import yaml
from dotenv import load_dotenv


# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

CONFIG_FILE = Path(__file__).parent / "config.yaml"


def load_config() -> dict:
    """Load configuration from config.yaml."""
    if not CONFIG_FILE.exists():
        print(f"ERROR: Configuration file not found: {CONFIG_FILE}", file=sys.stderr)
        sys.exit(1)
    with open(CONFIG_FILE) as f:
        return yaml.safe_load(f)


# ---------------------------------------------------------------------------
# Logging setup
# ---------------------------------------------------------------------------

def setup_logging(config: dict, log_output_override: str | None = None,
                  log_level_override: str | None = None) -> logging.Logger:
    """Configure and return the root logger based on config settings."""
    log_cfg = config.get("logging", {})

    level_name = log_level_override or log_cfg.get("level", "INFO")
    level = getattr(logging, level_name.upper(), logging.INFO)

    output = log_output_override or log_cfg.get("output", "screen")

    formatter = logging.Formatter(
        fmt="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    logger = logging.getLogger("mail_downloader")
    logger.setLevel(level)
    logger.handlers.clear()

    if output in ("screen", "both"):
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setFormatter(formatter)
        logger.addHandler(console_handler)

    if output in ("file", "both"):
        log_dir = Path(__file__).parent / log_cfg.get("log_dir", "logs")
        log_dir.mkdir(parents=True, exist_ok=True)
        log_file = log_dir / log_cfg.get("log_file", "mail_downloader.log")
        file_handler = logging.FileHandler(log_file, encoding="utf-8")
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)
        # Print log file location to stderr so it's visible even in file-only mode
        print(f"Logging to file: {log_file}", file=sys.stderr)

    return logger


# ---------------------------------------------------------------------------
# Credentials
# ---------------------------------------------------------------------------

def load_credentials(provider: str) -> tuple[str, str]:
    """Load email credentials from the .env file."""
    env_path = Path(__file__).parent / ".env"
    if not env_path.exists():
        raise FileNotFoundError(
            f".env file not found at {env_path}. "
            "Copy .env.example to .env and fill in your credentials."
        )
    load_dotenv(dotenv_path=env_path)

    if provider == "gmail":
        email_addr = os.getenv("GMAIL_EMAIL")
        password = os.getenv("GMAIL_APP_PASSWORD")
    elif provider == "yahoo":
        email_addr = os.getenv("YAHOO_EMAIL")
        password = os.getenv("YAHOO_APP_PASSWORD")
    else:
        raise ValueError(f"Unknown provider: {provider}")

    missing = []
    if not email_addr:
        missing.append(f"{provider.upper()}_EMAIL")
    if not password:
        missing.append(f"{provider.upper()}_APP_PASSWORD")
    if missing:
        raise ValueError(
            f"Missing credentials in .env: {', '.join(missing)}. "
            "See .env.example for reference."
        )

    return email_addr, password


# ---------------------------------------------------------------------------
# IMAP helpers
# ---------------------------------------------------------------------------

def connect_imap(host: str, port: int, email_addr: str, password: str,
                 logger: logging.Logger) -> imaplib.IMAP4_SSL:
    """Establish an authenticated IMAP SSL connection."""
    logger.info("Connecting to IMAP server %s:%s as %s", host, port, email_addr)
    try:
        mail = imaplib.IMAP4_SSL(host, port)
        mail.login(email_addr, password)
        logger.info("Authentication successful")
        return mail
    except imaplib.IMAP4.error as exc:
        logger.error("IMAP authentication failed: %s", exc)
        raise


def search_emails(mail: imaplib.IMAP4_SSL, mailbox: str, criteria: str,
                  logger: logging.Logger) -> list[bytes]:
    """Select mailbox and return a list of matching message IDs."""
    logger.info("Selecting mailbox: %s", mailbox)
    status, _ = mail.select(mailbox)
    if status != "OK":
        raise RuntimeError(f"Failed to select mailbox '{mailbox}'")

    logger.info("Searching with criteria: %s", criteria)
    status, data = mail.search(None, criteria)
    if status != "OK":
        raise RuntimeError(f"Search failed with status: {status}")

    message_ids = data[0].split()
    logger.info("Found %d message(s) matching criteria", len(message_ids))
    return message_ids


def fetch_email(mail: imaplib.IMAP4_SSL, msg_id: bytes,
                logger: logging.Logger) -> email.message.Message | None:
    """Fetch a single email by ID and return a parsed Message object."""
    status, data = mail.fetch(msg_id, "(RFC822)")
    if status != "OK" or not data or data[0] is None:
        logger.warning("Failed to fetch message ID %s", msg_id.decode())
        return None
    raw = data[0][1]
    return email.message_from_bytes(raw)


# ---------------------------------------------------------------------------
# Saving emails
# ---------------------------------------------------------------------------

def save_email(msg: email.message.Message, msg_id: bytes, provider: str,
               save_dir: Path, save_format: str, logger: logging.Logger) -> Path:
    """Save an email to disk in the configured format."""
    save_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_id = msg_id.decode().strip()
    base_name = f"{provider}_{timestamp}_{safe_id}"

    if save_format == "txt":
        subject = msg.get("Subject", "(no subject)")
        sender = msg.get("From", "(unknown)")
        date = msg.get("Date", "(unknown)")

        body_parts = []
        if msg.is_multipart():
            for part in msg.walk():
                if part.get_content_type() == "text/plain":
                    charset = part.get_content_charset() or "utf-8"
                    body_parts.append(part.get_payload(decode=True).decode(charset, errors="replace"))
        else:
            charset = msg.get_content_charset() or "utf-8"
            body_parts.append(msg.get_payload(decode=True).decode(charset, errors="replace"))

        out_path = save_dir / f"{base_name}.txt"
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(f"From: {sender}\n")
            f.write(f"Date: {date}\n")
            f.write(f"Subject: {subject}\n")
            f.write("-" * 60 + "\n")
            f.write("\n".join(body_parts))
    else:
        # Default: save raw .eml
        out_path = save_dir / f"{base_name}.eml"
        with open(out_path, "wb") as f:
            f.write(msg.as_bytes())

    logger.debug("Saved email to %s", out_path)
    return out_path


# ---------------------------------------------------------------------------
# Main download logic
# ---------------------------------------------------------------------------

def download_emails(provider: str, config: dict, criteria_override: str | None,
                    max_emails_override: int | None, logger: logging.Logger) -> int:
    """
    Connect to the mail provider, search for matching emails, and save them.
    Returns the number of emails downloaded.
    """
    imap_cfg = config["imap"][provider]
    search_cfg = config.get("search", {})
    dl_cfg = config.get("download", {})

    criteria = criteria_override or search_cfg.get("criteria", "UNSEEN")
    mailbox = search_cfg.get("mailbox", "INBOX")
    max_emails = max_emails_override if max_emails_override is not None else dl_cfg.get("max_emails", 50)
    save_dir = Path(__file__).parent / dl_cfg.get("save_dir", "downloaded_emails") / provider
    save_format = dl_cfg.get("save_format", "eml")

    logger.info("Provider: %s | Criteria: %s | Max emails: %s", provider, criteria,
                max_emails if max_emails else "unlimited")

    email_addr, password = load_credentials(provider)

    mail = connect_imap(
        host=imap_cfg["host"],
        port=imap_cfg["port"],
        email_addr=email_addr,
        password=password,
        logger=logger,
    )

    try:
        message_ids = search_emails(mail, mailbox, criteria, logger)

        if not message_ids:
            logger.info("No emails matched the search criteria.")
            return 0

        # Apply limit (take the most recent messages, which are last in IMAP)
        if max_emails and len(message_ids) > max_emails:
            logger.info("Limiting download to %d of %d matching emails", max_emails, len(message_ids))
            message_ids = message_ids[-max_emails:]

        downloaded = 0
        for idx, msg_id in enumerate(message_ids, start=1):
            logger.info("Fetching email %d/%d (ID: %s)", idx, len(message_ids), msg_id.decode())
            msg = fetch_email(mail, msg_id, logger)
            if msg is None:
                continue

            subject = msg.get("Subject", "(no subject)")
            sender = msg.get("From", "(unknown)")
            logger.info("  From: %s | Subject: %s", sender, subject)

            out_path = save_email(msg, msg_id, provider, save_dir, save_format, logger)
            logger.info("  Saved: %s", out_path.name)
            downloaded += 1

        logger.info("Download complete. %d email(s) saved to %s", downloaded, save_dir)
        return downloaded

    finally:
        try:
            mail.logout()
            logger.debug("IMAP connection closed")
        except Exception:
            pass


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Download emails from Gmail or Yahoo Mail via IMAP.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --provider gmail
  %(prog)s --provider yahoo --criteria "FROM boss@example.com"
  %(prog)s --provider gmail --criteria "SUBJECT Invoice" --max-emails 20
  %(prog)s --provider yahoo --log-output file --log-level DEBUG
        """,
    )
    parser.add_argument(
        "--provider", "-p",
        choices=["gmail", "yahoo"],
        required=True,
        help="Mail provider to connect to.",
    )
    parser.add_argument(
        "--criteria", "-c",
        default=None,
        help=(
            "IMAP search criteria (overrides config.yaml). "
            'Examples: "UNSEEN", "FROM someone@example.com", "SUBJECT Invoice", "ALL"'
        ),
    )
    parser.add_argument(
        "--max-emails", "-n",
        type=int,
        default=None,
        metavar="N",
        help="Maximum number of emails to download (overrides config.yaml). 0 = no limit.",
    )
    parser.add_argument(
        "--log-output",
        choices=["screen", "file", "both"],
        default=None,
        help="Log output destination (overrides config.yaml logging.output).",
    )
    parser.add_argument(
        "--log-level",
        choices=["DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL"],
        default=None,
        help="Log level (overrides config.yaml logging.level).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    config = load_config()

    logger = setup_logging(
        config,
        log_output_override=args.log_output,
        log_level_override=args.log_level,
    )

    logger.info("=== Mail Downloader starting ===")
    logger.debug("Config loaded from %s", CONFIG_FILE)

    try:
        count = download_emails(
            provider=args.provider,
            config=config,
            criteria_override=args.criteria,
            max_emails_override=args.max_emails,
            logger=logger,
        )
        logger.info("=== Done. %d email(s) downloaded. ===", count)
    except FileNotFoundError as exc:
        logger.error("%s", exc)
        sys.exit(1)
    except ValueError as exc:
        logger.error("%s", exc)
        sys.exit(1)
    except RuntimeError as exc:
        logger.error("Runtime error: %s", exc)
        sys.exit(1)
    except KeyboardInterrupt:
        logger.info("Interrupted by user.")
        sys.exit(0)


if __name__ == "__main__":
    main()
