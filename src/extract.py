r"""
Extract Zendesk side-conversation data for a chosen period and save it as Parquet files.

What it pulls:
  1. Every side-conversation event (messages, replies, open/close updates) in the period
  2. The tickets those side conversations belong to
  3. Lookup tables: ticket fields (+ dropdown options), ticket forms, groups, organisations

Output (in data\raw):
  side_convo_events.parquet    one row per side-conversation event
  tickets.parquet              one row per ticket
  ticket_custom_values.parquet one row per ticket per filled custom field
  ticket_fields.parquet, ticket_field_options.parquet, ticket_forms.parquet,
  groups.parquet, organizations.parquet

Run from the project folder:   python src\extract.py
"""

import json
import os
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import truststore
truststore.inject_into_ssl()  # use Windows' trusted certificates (needed on the company network)

import pandas as pd
import requests
from dotenv import load_dotenv

# ======================= SETTINGS YOU CAN CHANGE =======================
REPORT_START = "2026-07-01"  # first day of the reporting period (local time)
REPORT_END = "2026-10-31"    # last day of the reporting period, inclusive
LOOKBACK_DAYS = 31           # extra days pulled BEFORE the period, so conversations that
                             # started earlier are recognised and left out
REPLY_DAYS = 31              # extra days pulled AFTER the period, so conversations started
                             # near the end still have time to receive replies
# A side conversation is reported in the period if CS's first message falls within it.
# Its replies are followed up to REPLY_DAYS after the period ends (or until today).
# =======================================================================

LOCAL_TZ = timezone(timedelta(hours=8))
PROJECT_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_DIR / "data" / "raw"

load_dotenv(PROJECT_DIR / ".env")
SUBDOMAIN = os.getenv("ZENDESK_SUBDOMAIN")
CLIENT_ID = os.getenv("ZENDESK_CLIENT_ID")
CLIENT_SECRET = os.getenv("ZENDESK_CLIENT_SECRET")
if not all([SUBDOMAIN, CLIENT_ID, CLIENT_SECRET]):
    sys.exit("Missing ZENDESK_SUBDOMAIN, ZENDESK_CLIENT_ID or ZENDESK_CLIENT_SECRET in .env")

BASE_URL = f"https://{SUBDOMAIN}.zendesk.com"


class ZendeskClient:
    """Handles the OAuth pass, renews it before it expires, and retries politely."""

    def __init__(self):
        self.session = requests.Session()
        self.token_expires_at = 0.0
        self.calls = 0

    def _get_new_pass(self):
        resp = requests.post(
            f"{BASE_URL}/oauth/tokens",
            json={
                "grant_type": "client_credentials",
                "client_id": CLIENT_ID,
                "client_secret": CLIENT_SECRET,
                "scope": "read",
            },
            timeout=30,
        )
        if resp.status_code != 200:
            sys.exit(f"Could not get an OAuth pass: {resp.status_code} {resp.text}")
        data = resp.json()
        self.session.headers["Authorization"] = f"Bearer {data['access_token']}"
        # renew 2 minutes before the pass actually expires
        self.token_expires_at = time.time() + int(data.get("expires_in", 1800)) - 120

    def get(self, url, params=None):
        if url.startswith("/"):
            url = BASE_URL + url
        for attempt in range(1, 7):
            if time.time() >= self.token_expires_at:
                self._get_new_pass()
            resp = self.session.get(url, params=params, timeout=60)
            self.calls += 1
            if resp.status_code == 429:  # too many requests: wait as instructed
                wait = int(resp.headers.get("Retry-After", 60))
                print(f"    Zendesk rate limit reached, waiting {wait} seconds...")
                time.sleep(wait)
                continue
            if resp.status_code == 401:  # pass rejected: get a fresh one and retry
                self.token_expires_at = 0
                continue
            if resp.status_code >= 500:  # Zendesk-side hiccup: wait and retry
                time.sleep(10 * attempt)
                continue
            resp.raise_for_status()
            return resp.json()
        raise RuntimeError(f"Gave up on {url} after several attempts")

    def get_all(self, url, key, params=None):
        """Follow pagination until every item has been collected."""
        items = []
        while url:
            data = self.get(url, params)
            items.extend(data.get(key, []))
            params = None  # the next-page link already contains the parameters
            meta = data.get("meta") or {}
            if meta.get("has_more"):
                url = (data.get("links") or {}).get("next")
            else:
                url = data.get("next_page")
        return items


# ---------------------------------------------------------------- events

def extract_events(client, start_ts, end_ts):
    url = "/api/v2/tickets/side_conversations/events.json"
    params = {"start_time": start_ts}
    events, page, last_end_time = [], 0, None
    while True:
        data = client.get(url, params)
        batch = data.get("events", [])
        events.extend(batch)
        page += 1
        end_time = data.get("end_time")
        print(f"    Page {page}: {len(batch)} events (running total {len(events):,})")
        if (not batch or data.get("end_of_stream") or end_time is None
                or end_time == last_end_time or end_time >= end_ts):
            break
        last_end_time = end_time
        next_page = data.get("next_page")
        if not next_page:
            break
        url, params = next_page, None
    return events


def flatten_events(events):
    rows = []
    for e in events:
        msg = e.get("message") or {}
        actor = e.get("actor") or {}
        sender = msg.get("from") or {}
        recipients = msg.get("to") or []
        updates = e.get("updates") or {}
        rows.append({
            "event_id": e.get("id"),
            "side_conversation_id": e.get("side_conversation_id"),
            "ticket_id": e.get("ticket_id"),
            "event_type": e.get("type"),
            "via": e.get("via"),
            "created_at": e.get("created_at"),
            "actor_name": actor.get("name"),
            "actor_email": actor.get("email"),
            "actor_user_id": actor.get("user_id"),
            "subject": msg.get("subject"),
            "body": msg.get("body"),
            "from_name": sender.get("name"),
            "from_email": sender.get("email"),
            "from_user_id": sender.get("user_id"),
            "to_names": "; ".join(str(p["name"]) for p in recipients if p.get("name")),
            "to_emails": "; ".join(str(p["email"]) for p in recipients if p.get("email")),
            "to_count": len(recipients),
            "state_update": updates.get("state"),
            "subject_update": updates.get("subject"),
        })
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df["created_at"] = pd.to_datetime(df["created_at"], utc=True, format="ISO8601")
    for col in ("ticket_id", "actor_user_id", "from_user_id"):
        df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")
    return df


# ---------------------------------------------------------------- tickets

def extract_tickets(client, ticket_ids):
    ids = sorted(ticket_ids)
    tickets = []
    for i in range(0, len(ids), 100):  # Zendesk allows up to 100 tickets per request
        chunk = ids[i:i + 100]
        data = client.get("/api/v2/tickets/show_many.json", {"ids": ",".join(map(str, chunk))})
        tickets.extend(data.get("tickets", []))
        print(f"    {min(i + 100, len(ids)):,} of {len(ids):,} tickets requested")
    return tickets


def flatten_tickets(tickets):
    ticket_rows, value_rows = [], []
    for t in tickets:
        ticket_rows.append({
            "ticket_id": t.get("id"),
            "created_at": t.get("created_at"),
            "updated_at": t.get("updated_at"),
            "status": t.get("status"),
            "priority": t.get("priority"),
            "type": t.get("type"),
            "subject": t.get("subject"),
            "channel": (t.get("via") or {}).get("channel"),
            "ticket_form_id": t.get("ticket_form_id"),
            "group_id": t.get("group_id"),
            "organization_id": t.get("organization_id"),
            "requester_id": t.get("requester_id"),
            "assignee_id": t.get("assignee_id"),
            "brand_id": t.get("brand_id"),
            "tags": "; ".join(t.get("tags") or []),
        })
        for field in t.get("custom_fields") or []:
            value = field.get("value")
            if value in (None, "", []):
                continue
            if isinstance(value, list):
                value = "; ".join(map(str, value))
            value_rows.append({"ticket_id": t.get("id"), "field_id": field.get("id"), "value": str(value)})

    tickets_df = pd.DataFrame(ticket_rows)
    if not tickets_df.empty:
        for col in ("created_at", "updated_at"):
            tickets_df[col] = pd.to_datetime(tickets_df[col], utc=True, format="ISO8601")
        for col in ("ticket_form_id", "group_id", "organization_id", "requester_id", "assignee_id", "brand_id"):
            tickets_df[col] = pd.to_numeric(tickets_df[col], errors="coerce").astype("Int64")
    values_df = pd.DataFrame(value_rows, columns=["ticket_id", "field_id", "value"])
    return tickets_df, values_df


# ---------------------------------------------------------------- lookups

def extract_lookups(client, organization_ids):
    fields = client.get_all("/api/v2/ticket_fields.json", "ticket_fields")
    fields_df = pd.DataFrame(
        [{"field_id": f["id"], "title": f.get("title"), "type": f.get("type"), "active": f.get("active")}
         for f in fields], columns=["field_id", "title", "type", "active"])
    options_df = pd.DataFrame(
        [{"field_id": f["id"], "option_name": o.get("name"), "option_value": o.get("value")}
         for f in fields for o in (f.get("custom_field_options") or [])],
        columns=["field_id", "option_name", "option_value"])

    forms = client.get_all("/api/v2/ticket_forms.json", "ticket_forms")
    forms_df = pd.DataFrame([{"ticket_form_id": f["id"], "form_name": f.get("name")} for f in forms],
                            columns=["ticket_form_id", "form_name"])

    groups = client.get_all("/api/v2/groups.json", "groups")
    groups_df = pd.DataFrame([{"group_id": g["id"], "group_name": g.get("name")} for g in groups],
                             columns=["group_id", "group_name"])

    orgs = []
    ids = sorted(organization_ids)
    for i in range(0, len(ids), 100):
        chunk = ids[i:i + 100]
        data = client.get("/api/v2/organizations/show_many.json", {"ids": ",".join(map(str, chunk))})
        orgs.extend(data.get("organizations", []))
    orgs_df = pd.DataFrame([{"organization_id": o["id"], "org_name": o.get("name")} for o in orgs],
                           columns=["organization_id", "org_name"])
    return fields_df, options_df, forms_df, groups_df, orgs_df


# ---------------------------------------------------------------- main

def main():
    started = time.time()
    report_start = datetime.fromisoformat(REPORT_START).replace(tzinfo=LOCAL_TZ)
    report_end = datetime.fromisoformat(REPORT_END).replace(tzinfo=LOCAL_TZ) + timedelta(days=1)  # inclusive
    start_dt = report_start - timedelta(days=LOOKBACK_DAYS)
    end_dt = min(report_end + timedelta(days=REPLY_DAYS), datetime.now(LOCAL_TZ) - timedelta(minutes=5))
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    client = ZendeskClient()

    print(f"Reporting period: {REPORT_START} to {REPORT_END}")
    print(f"Extracting side-conversation events from {start_dt:%Y-%m-%d} to {end_dt - timedelta(seconds=1):%Y-%m-%d} "
          "(local time, includes the before/after buffers)")
    (RAW_DIR / "extract_settings.json").write_text(json.dumps({
        "report_start": REPORT_START, "report_end": REPORT_END,
        "extract_start": f"{start_dt:%Y-%m-%d}", "extract_end": f"{end_dt - timedelta(seconds=1):%Y-%m-%d}",
        "extracted_at": f"{datetime.now(LOCAL_TZ):%Y-%m-%d %H:%M}",
    }, indent=2))

    print("\nStep 1 of 3: side-conversation events")
    events = extract_events(client, int(start_dt.timestamp()), int(end_dt.timestamp()))
    events_df = flatten_events(events)
    if events_df.empty:
        sys.exit("No side-conversation events found in this period.")
    events_df = events_df[(events_df["created_at"] >= start_dt) & (events_df["created_at"] < end_dt)]
    events_df.to_parquet(RAW_DIR / "side_convo_events.parquet", index=False)
    print(f"    Saved {len(events_df):,} events")

    print("\nStep 2 of 3: tickets")
    ticket_ids = events_df["ticket_id"].dropna().astype(int).unique()
    tickets = extract_tickets(client, ticket_ids)
    tickets_df, values_df = flatten_tickets(tickets)
    tickets_df.to_parquet(RAW_DIR / "tickets.parquet", index=False)
    values_df.to_parquet(RAW_DIR / "ticket_custom_values.parquet", index=False)
    print(f"    Saved {len(tickets_df):,} tickets")
    missing = len(ticket_ids) - len(tickets_df)
    if missing > 0:
        print(f"    Note: {missing:,} tickets were not returned (usually deleted tickets)")

    print("\nStep 3 of 3: lookup tables (fields, forms, groups, organisations)")
    org_ids = tickets_df["organization_id"].dropna().astype(int).unique() if not tickets_df.empty else []
    fields_df, options_df, forms_df, groups_df, orgs_df = extract_lookups(client, org_ids)
    fields_df.to_parquet(RAW_DIR / "ticket_fields.parquet", index=False)
    options_df.to_parquet(RAW_DIR / "ticket_field_options.parquet", index=False)
    forms_df.to_parquet(RAW_DIR / "ticket_forms.parquet", index=False)
    groups_df.to_parquet(RAW_DIR / "groups.parquet", index=False)
    orgs_df.to_parquet(RAW_DIR / "organizations.parquet", index=False)
    print("    Saved lookup tables")

    # ------------------------------------------------------------ summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Events:              {len(events_df):,}")
    for event_type, n in events_df["event_type"].value_counts().items():
        print(f"   {event_type:<16} {n:,}")
    print(f"Side conversations:  {events_df['side_conversation_id'].nunique():,}")
    print(f"Tickets:             {len(tickets_df):,}")

    creates = events_df[(events_df["event_type"] == "create")
                        & (events_df["created_at"] >= report_start) & (events_df["created_at"] < report_end)]
    print(f"\nSide conversations started in the reporting period ({REPORT_START} to {REPORT_END}): "
          f"{creates['side_conversation_id'].nunique():,}")

    print(f"\nAPI calls: {client.calls:,}   Time taken: {(time.time() - started) / 60:.1f} minutes")
    print(f"Files saved in: {RAW_DIR}")


if __name__ == "__main__":
    main()
