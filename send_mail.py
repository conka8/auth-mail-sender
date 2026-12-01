#!/usr/bin/env python3
"""Email the assistants in config.env one by one, INTERVAL_MINUTES apart, then exit.

Addresses are checked first (format, duplicates, domain accepts mail); bad ones are skipped.
Every address sent to is recorded in sent.txt and never emailed again.
Progress is printed as it happens. Press Ctrl+C to stop at any time.

AUTH=resend (default): sends through the Resend API (resend.com) with RESEND_API_KEY.
  TEMPLATE_ID set: uses that published Resend template (TEMPLATE_VARS fill its variables)
  instead of message.txt.
AUTH=oauth (Outlook): signs in with Microsoft OAuth2. The first run prints a code to
enter at microsoft.com/link; the login is then saved in token.json and refreshed itself.
AUTH=password: plain SMTP password login (GMX, etc.).

Usage: python3 send_mail.py [--dry-run] [--login]
  --dry-run  print the emails instead of sending them
  --login    only sign in to Microsoft (saves token.json), send nothing
"""
import json
import urllib.error
import urllib.parse
import urllib.request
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
TOKEN_FILE = HERE / "token.json"
MS_AUTH = "https://login.microsoftonline.com/consumers/oauth2/v2.0"
MS_SCOPE = "https://outlook.office.com/SMTP.Send offline_access"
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


def sent_times():
    times = []
    if SENT_FILE.exists():
        for line in SENT_FILE.read_text().splitlines():
            parts = line.split("\t")
            if len(parts) == 2:
                try:
                    times.append(datetime.strptime(parts[1].strip(), "%Y-%m-%d %H:%M:%S")
                                 .replace(tzinfo=TIMEZONE))
                except ValueError:
                    pass
    return times


def wait_for_quota(cfg):
    """Sleep while the daily / monthly send limit is used up (rolling 24h / 30 days)."""
    limits = [(int(cfg.get("DAILY_LIMIT", 100)), timedelta(days=1), "daily"),
              (int(cfg.get("MONTHLY_LIMIT", 3000)), timedelta(days=30), "monthly")]
    while True:
        now = datetime.now(TIMEZONE)
        times = sent_times()
        wait_until = None
        for limit, window, name in limits:
            recent = sorted(t for t in times if t > now - window)
            if limit > 0 and len(recent) >= limit:
                free_at = recent[len(recent) - limit] + window + timedelta(minutes=1)
                if wait_until is None or free_at > wait_until:
                    wait_until, reason = free_at, f"{name} limit {limit} reached"
        if wait_until is None:
            return
        log(f"{reason}, waiting until {wait_until:%Y-%m-%d %H:%M:%S}")
        time.sleep(max(60, (wait_until - now).total_seconds()))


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
    msg["X-Stamp"] = stamp
    msg.set_content(body)
    return msg


def ms_post(endpoint, data):
    req = urllib.request.Request(f"{MS_AUTH}/{endpoint}", urllib.parse.urlencode(data).encode())
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        return json.load(e)


def save_token(tok):
    tok["expires_at"] = time.time() + int(tok.get("expires_in", 3600)) - 120
    TOKEN_FILE.write_text(json.dumps(tok))
    TOKEN_FILE.chmod(0o600)


def ms_login(cfg):
    """Device-code sign-in: user opens a URL and types a code."""
    client_id = cfg.get("CLIENT_ID", "")
    if not client_id:
        sys.exit("CLIENT_ID is empty in config.env (see the comment there)")
    dc = ms_post("devicecode", {"client_id": client_id, "scope": MS_SCOPE})
    if "device_code" not in dc:
        sys.exit(f"Microsoft login failed: {dc.get('error_description', dc)}")
    print(f"\n>>> Open {dc['verification_uri']} and enter code: {dc['user_code']}\n"
          f">>> Sign in as {cfg['FROM_ADDR']}\n", flush=True)
    interval = int(dc.get("interval", 5))
    deadline = time.time() + int(dc.get("expires_in", 900))
    while time.time() < deadline:
        time.sleep(interval)
        tok = ms_post("token", {"client_id": client_id, "device_code": dc["device_code"],
                                "grant_type": "urn:ietf:params:oauth:grant-type:device_code"})
        if "access_token" in tok:
            save_token(tok)
            log("Microsoft login OK, saved token.json")
            return tok
        if tok.get("error") == "slow_down":
            interval += 5
        elif tok.get("error") != "authorization_pending":
            sys.exit(f"Microsoft login failed: {tok.get('error_description', tok)}")
    sys.exit("Microsoft login timed out, run again")


def access_token(cfg):
    if TOKEN_FILE.exists():
        tok = json.loads(TOKEN_FILE.read_text())
        if time.time() < tok.get("expires_at", 0):
            return tok["access_token"]
        if tok.get("refresh_token"):
            new = ms_post("token", {"client_id": cfg["CLIENT_ID"], "grant_type": "refresh_token",
                                    "refresh_token": tok["refresh_token"], "scope": MS_SCOPE})
            if "access_token" in new:
                new.setdefault("refresh_token", tok["refresh_token"])
                save_token(new)
                return new["access_token"]
            log(f"token refresh failed ({new.get('error')}), signing in again")
    return ms_login(cfg)["access_token"]


def auth_mode(cfg):
    return cfg.get("AUTH", "resend").lower()


def use_oauth(cfg):
    return auth_mode(cfg) == "oauth"


def template_vars(cfg, stamp):
    """TEMPLATE_VARS=NAME=Alice;ORDER=123  ->  {"NAME": "Alice", "ORDER": "123"}"""
    out = {}
    for pair in cfg.get("TEMPLATE_VARS", "").split(";"):
        if "=" in pair:
            key, value = pair.split("=", 1)
            out[key.strip()] = value.strip().replace("{time}", stamp)
    return out


def send_resend(cfg, msg):
    payload = {"from": msg["From"], "to": [msg["To"]]}
    template_id = cfg.get("TEMPLATE_ID", "")
    if template_id:
        # template supplies the body; subject/from here override the template's defaults
        payload["template"] = {"id": template_id,
                               "variables": template_vars(cfg, msg["X-Stamp"])}
        if cfg.get("SUBJECT"):
            payload["subject"] = msg["Subject"]
    else:
        payload["subject"] = msg["Subject"]
        payload["text"] = msg.get_content()
    req = urllib.request.Request(
        "https://api.resend.com/emails", json.dumps(payload).encode(),
        headers={"Authorization": f"Bearer {cfg['RESEND_API_KEY']}",
                 "Content-Type": "application/json", "User-Agent": "auto-mailer/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        raise OSError(f"Resend {e.code}: {e.read().decode(errors='replace')}") from None


def send(cfg, msg):
    if auth_mode(cfg) == "resend":
        send_resend(cfg, msg)
        return
    with smtplib.SMTP(cfg.get("SMTP_HOST", "smtp-mail.outlook.com"), int(cfg.get("SMTP_PORT", 587))) as s:
        s.starttls()
        s.ehlo()
        if use_oauth(cfg):
            xoauth = f"user={cfg['FROM_ADDR']}\x01auth=Bearer {access_token(cfg)}\x01\x01"
            # first call sends the token; a second call means the server rejected it -> empty reply
            s.auth("XOAUTH2", lambda challenge=None: xoauth if challenge is None else "",
                   initial_response_ok=True)
        else:
            s.login(cfg["FROM_ADDR"], cfg["PASSWORD"])
        s.send_message(msg)


def main():
    cfg = load_config()
    dry_run = "--dry-run" in sys.argv
    if "--login" in sys.argv:
        ms_login(cfg)
        return
    if auth_mode(cfg) == "resend" and not dry_run and not cfg.get("RESEND_API_KEY"):
        sys.exit("RESEND_API_KEY is empty in config.env (resend.com -> API Keys)")
    if use_oauth(cfg) and not dry_run:
        access_token(cfg)  # sign in up front, before the send loop
    interval = int(cfg.get("INTERVAL_MINUTES", 10))
    log("checking addresses...")
    addrs = check_addresses(recipients(cfg))
    if not addrs:
        log("no valid addresses, nothing to send")
        return
    log(f"start: {len(addrs)} assistants, every {interval} min (Ctrl+C to stop)")
    for i, to in enumerate(addrs, 1):
        if not dry_run:
            wait_for_quota(cfg)
        msg = build_message(cfg, to, datetime.now(TIMEZONE))
        if dry_run:
            print(msg, flush=True)
        else:
            try:
                send(cfg, msg)
            except (smtplib.SMTPException, OSError) as e:
                log(f"FAILED to send to {to} ({i}/{len(addrs)}): {e}")
                if "quota" in str(e).lower():
                    log("Resend quota exceeded, stopping; run again later to send the rest")
                    return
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
