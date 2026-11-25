#!/usr/bin/env python3
"""Email the assistants in config.env one by one, INTERVAL_MINUTES apart, then exit.

Addresses are checked first (format, duplicates, domain accepts mail); bad ones are skipped.
Every address sent to is recorded in sent.txt and never emailed again.
Progress is printed as it happens. Press Ctrl+C to stop at any time.

Sends through GMX (mail.gmx.com) by default; any SMTP server that accepts a
password login works by changing SMTP_HOST / SMTP_PORT in config.env.

Usage: python3 send_mail.py [--dry-run]
  --dry-run  print the emails instead of sending them
"""
import re
import smtplib
import subprocess
import sys
import time
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from zoneinfo import ZoneInfo

HERE = Path(__file__).resolve().parent
TIMEZONE = ZoneInfo("Asia/Tokyo")
SENT_FILE = HERE / "sent.txt"
EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+-]+@([A-Za-z0-9-]+\.)+[A-Za-z]{2,}$")


def load_config():
    cfg = {}
    for line in (HERE / "config.env").read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            cfg[key.strip()] = value.strip()
    return cfg


def log(text):
    print(f"{datetime.now(TIMEZONE):%Y-%m-%d %H:%M:%S} {text}", flush=True)


def recipients(cfg):
    return [a.strip() for a in cfg["TO_ADDRS"].split(",") if a.strip()]


def domain_accepts_mail(domain):
    for record in ("MX", "A"):
        out = subprocess.run(["dig", "+short", "+time=3", "+tries=2", record, domain],
                             capture_output=True, text=True).stdout.strip()
        if out:
            return True
    return False


def load_sent():
    if not SENT_FILE.exists():
        return set()
    return {line.split()[0].lower() for line in SENT_FILE.read_text().splitlines() if line.strip()}


def record_sent(addr):
    with SENT_FILE.open("a") as f:
        f.write(f"{addr}\t{datetime.now(TIMEZONE):%Y-%m-%d %H:%M:%S}\n")


def check_addresses(addrs):
    good, seen, sent = [], set(), load_sent()
    for addr in addrs:
        if not EMAIL_RE.match(addr):
            log(f"SKIP {addr}: invalid format")
        elif addr.lower() in sent:
            log(f"SKIP {addr}: already sent before")
        elif addr.lower() in seen:
            log(f"SKIP {addr}: duplicate")
        elif not domain_accepts_mail(addr.split("@")[1]):
            log(f"SKIP {addr}: domain {addr.split('@')[1]} has no mail server")
        else:
            good.append(addr)
            seen.add(addr.lower())
    return good


def build_message(cfg, to, now):
    stamp = now.strftime("%Y-%m-%d %H:%M")
    body = (HERE / "message.txt").read_text().replace("{time}", stamp)
    msg = EmailMessage()
    msg["From"] = cfg["FROM_ADDR"]
    msg["To"] = to
    msg["Subject"] = cfg.get("SUBJECT", "Update").replace("{time}", stamp)
    msg.set_content(body)
    return msg


def send(cfg, msg):
    with smtplib.SMTP(cfg.get("SMTP_HOST", "mail.gmx.com"), int(cfg.get("SMTP_PORT", 587))) as s:
        s.starttls()
        s.login(cfg["FROM_ADDR"], cfg["PASSWORD"])
        s.send_message(msg)


def main():
    cfg = load_config()
    dry_run = "--dry-run" in sys.argv
    interval = int(cfg.get("INTERVAL_MINUTES", 10))
    log("checking addresses...")
    addrs = check_addresses(recipients(cfg))
    if not addrs:
        log("no valid addresses, nothing to send")
        return
    log(f"start: {len(addrs)} assistants, every {interval} min (Ctrl+C to stop)")
    for i, to in enumerate(addrs, 1):
        msg = build_message(cfg, to, datetime.now(TIMEZONE))
        if dry_run:
            print(msg, flush=True)
        else:
            try:
                send(cfg, msg)
            except (smtplib.SMTPException, OSError) as e:
                log(f"FAILED to send to {to} ({i}/{len(addrs)}): {e}")
                continue
            record_sent(to)
        log(f"sent to {to} ({i}/{len(addrs)})" + (" [dry run]" if dry_run else ""))
        if i < len(addrs):
            next_at = datetime.now(TIMEZONE) + timedelta(minutes=interval)
            log(f"next: {addrs[i]} at {next_at:%H:%M:%S}")
            time.sleep(interval * 60)
    log("done: all assistants emailed")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print()
        log("stopped by Ctrl+C")
