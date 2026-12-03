r"""
Turn the raw Zendesk extracts (data\raw) into analysis-ready tables.

Output:
  data\processed\sideconvo_messages.parquet
      one row per side-conversation message, with ticket details attached
      (like the previous "Raw Data" sheet)
  data\processed\sideconvo_conversations.parquet
      one row per side conversation: who it was with, when it started,
      when the company first wrote, when the other party first replied,
      and the response time in hours
  output\counterparty_list.xlsx
      every party CS side-conversed with (vendor domains, strategic partner, internal colleagues), with counts.
      Use it to check and build the vendor list.

Vendor names: if data\VendorEmail.xlsx exists, each conversation's other-party emails are
matched to it (exact email first, then the email's domain). Vendor ID, name and email columns
are found automatically from the headers. Unmatched external parties keep their email domain.

Run from the project folder:   python src\transform.py
In Jupyter:                    %run src/transform.py
Another period (e.g. a backup):
    %run src/transform.py --raw data/archive_2026-04_to_2026-07/raw --out data/archive_2026-04_to_2026-07/processed
"""

import json
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd

# ======================= SETTINGS YOU CAN CHANGE =======================
# Email domains that belong to company staff. Used to label conversations with
# internal business units as "Internal (Company)".
INTERNAL_DOMAINS = ["example-company.com", "zendesk.com"]

# Free email providers: for these, the full email address is used as the
# counterparty instead of the domain (so different gmail users aren't lumped together)
PUBLIC_EMAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "hotmail.com",
    "outlook.com", "live.com", "msn.com", "icloud.com", "me.com", "qq.com", "163.com", "126.com",
}
# Email domains belonging to the strategic partner, reported as their own party type
PARTNER_DOMAINS = ["partner.example"]

TIMEZONE = "Etc/GMT-8"  # UTC+8; set to your local time zone
# =======================================================================

# Automatic replies: these are tagged and NOT counted as a genuine reply.
# Each is a regular-expression pattern, matched case-insensitively against the
# message subject and the start of the message body. Add phrases as you find them.
DELIVERY_FAILURE_PATTERNS = [
    r"delivery has failed", r"undeliverable", r"delivery status notification",
    r"could ?n[o']t be delivered", r"was not delivered", r"delivery (to the following recipients )?failed",
    r"mail delivery failed", r"returned mail", r"mailbox (is )?full", r"mailbox.{0,40}full",
    r"(can ?not|can't|unable to) accept (new )?messages",
]
DELIVERY_FAILURE_SENDERS = [r"mailer-daemon", r"postmaster", r"microsoftexchange"]
# Warnings from the company's own email system about sending to external parties.
# A message counts as a warning only if it comes from a no-reply/system sender.
# Replies from colleagues that carry an "external email" banner are kept as real replies.
WARNING_MAX_OTHER_CHARS = 80   # more text than this besides the banner = a real reply
EXTERNAL_WARNING_PATTERNS = [
    r"external (email|e-mail|recipient|party|parties|sender|domain)",
    r"outside (of )?(your|the|our) organi[sz]ation", r"sent to an? external",
]
OUT_OF_OFFICE_PATTERNS = [
    r"out of (the )?office", r"automatic reply", r"auto-?reply", r"autoreply",
    r"i am currently away", r"i'm currently away",
]

# The CS team = everyone who has started a side conversation. Filled in automatically.
CS_SENDERS = set()

PROJECT_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_DIR / "data" / "raw"
PROCESSED_DIR = PROJECT_DIR / "data" / "processed"
OUTPUT_DIR = PROJECT_DIR / "output"
VENDOR_FILE = PROJECT_DIR / "data" / "VendorEmail.xlsx"
VENDOR_SHEET = 0  # first sheet of the vendor file; or type the sheet name in quotes
# Column names in the vendor file. None = detect automatically from the headers.
VENDOR_COLUMNS = {"id": None, "name": None, "email": None}


# ---------------------------------------------------------------- helpers

def read_raw(name):
    path = RAW_DIR / f"{name}.parquet"
    if not path.exists():
        sys.exit(f"Missing {path}. Run src\\extract.py first.")
    return pd.read_parquet(path)


def domain_of(email):
    if not isinstance(email, str) or "@" not in email:
        return None
    return email.strip().lower().rsplit("@", 1)[1]


def is_internal(email):
    d = domain_of(email)
    return d is not None and any(d == x or d.endswith("." + x) for x in INTERNAL_DOMAINS)


def counterparty_key(email):
    d = domain_of(email)
    if d is None:
        return None
    if d in PUBLIC_EMAIL_DOMAINS or is_internal(email):
        return email.strip().lower()  # individual person, not a company domain
    return d


def is_partner(email):
    d = domain_of(email)
    return d is not None and any(d == x or d.endswith("." + x) for x in PARTNER_DOMAINS)


def party_type(email):
    d = domain_of(email)
    if d is None:
        return "(no recipient found)"
    if is_internal(email):
        return "Internal (Company)"
    if any(d == x or d.endswith("." + x) for x in PARTNER_DOMAINS):
        return "Partner"
    return "External"


def is_counterparty(email):
    """A possible 'other side': not a CS team member and not a Zendesk system address."""
    d = domain_of(email)
    return d is not None and email not in CS_SENDERS and not d.endswith("zendesk.com")


def split_emails(text):
    if not isinstance(text, str):
        return []
    return [e.strip().lower() for e in re.split(r"[;,\s]+", text) if "@" in e]


def _find_column(columns, wanted, exclude=()):
    """Find a column whose lower-case name contains one of the wanted words."""
    for word in wanted:
        for c in columns:
            name = str(c).strip().lower()
            if c not in exclude and word in name:
                return c
    return None


def load_vendor_list():
    """Read data\\VendorEmail.xlsx. Returns (email_map, domain_map) of
    email/domain -> (vendor_id, vendor_name), or None if the file is not there."""
    if not VENDOR_FILE.exists():
        return None
    vendors = pd.read_excel(VENDOR_FILE, sheet_name=VENDOR_SHEET)
    cols = list(vendors.columns)
    email_col = VENDOR_COLUMNS["email"] or _find_column(cols, ["email", "e-mail", "mail"])
    name_col = VENDOR_COLUMNS["name"] or _find_column(cols, ["vendor name", "name"], exclude=[email_col])
    id_col = VENDOR_COLUMNS["id"] or _find_column(cols, ["vendor id", "vendor account", "id", "account", "code"],
                                                  exclude=[email_col, name_col])
    if email_col is None or name_col is None:
        print(f"Note: could not find the vendor name and email columns in {VENDOR_FILE.name} "
              f"(columns found: {cols}). Set VENDOR_COLUMNS at the top of transform.py. "
              "Grouping by email domain instead.")
        return None
    print(f"Vendor list: {len(vendors):,} rows. Using columns  name='{name_col}', "
          f"email='{email_col}', id='{id_col}'")

    vendors = vendors.dropna(subset=[name_col]).copy()
    vendors["_name"] = vendors[name_col].astype(str).str.strip()
    vendors["_id"] = vendors[id_col].astype(str).str.strip().str.replace(r"\.0$", "", regex=True) \
        if id_col is not None else ""
    # Several vendor IDs with the same name are reported as one vendor (e.g. one company with
    # several vendor accounts); its vendor_id lists all of them.
    ids_by_name = vendors.groupby("_name")["_id"].agg(lambda x: "; ".join(sorted(set(i for i in x if i))))
    vendors["_id"] = vendors["_name"].map(ids_by_name)

    email_map, domain_candidates, skipped_internal = {}, {}, 0
    for vid, vname, emails in zip(vendors["_id"], vendors["_name"], vendors[email_col]):
        vendor = (vid, vname)
        for email in split_emails(str(emails)):
            if is_internal(email) or is_partner(email):
                skipped_internal += 1
                continue  # a company or partner address is never treated as a vendor
            email_map[email] = vendor
            d = domain_of(email)
            if d and d not in PUBLIC_EMAIL_DOMAINS and not is_internal(email):
                domain_candidates.setdefault(d, set()).add(vendor)
    # a domain is only used for matching if it belongs to exactly one vendor
    domain_map = {d: next(iter(v)) for d, v in domain_candidates.items() if len(v) == 1}
    shared = sorted(d for d, v in domain_candidates.items() if len(v) > 1)
    if skipped_internal:
        print(f"   Ignored {skipped_internal} company/partner addresses found in the vendor list")
    print(f"   {len(email_map):,} email addresses, {len(domain_map):,} vendor domains"
          + (f" ({len(shared)} domains shared by several vendors are matched by exact email only)"
             if shared else ""))
    return email_map, domain_map


def match_vendor(emails_text, email_map, domain_map):
    """Match a conversation's other-party emails to the vendor list:
    exact email first, then the email's domain."""
    emails = [e for e in split_emails(emails_text) if not is_internal(e) and not is_partner(e)]
    for e in emails:
        if e in email_map:
            return (*email_map[e], "vendor list (email)")
    for e in emails:
        d = domain_of(e)
        if d in domain_map:
            return (*domain_map[d], "vendor list (domain)")
    return (None, None, None)


def detect_auto_replies(msgs):
    """Return the auto-reply type for each message (None for normal messages)."""
    def matches(series, patterns):
        return series.str.contains("|".join(patterns), case=False, regex=True, na=False)

    text = msgs["subject"].fillna("") + " " + msgs["body"].fillna("").str[:600]
    sender = msgs["sender_email"].fillna("") + " " + msgs["from_name"].fillna("")
    inbound = msgs["direction"] == "inbound (other party)"
    internal_non_cs = msgs["sender_email"].map(lambda e: is_internal(e) and e not in CS_SENDERS)
    no_reply_sender = matches(msgs["sender_email"].fillna(""), [r"no-?reply", r"do-?not-?reply"])

    failure = matches(sender, DELIVERY_FAILURE_SENDERS) | matches(text, DELIVERY_FAILURE_PATTERNS)
    warning_pattern = re.compile("|".join(EXTERNAL_WARNING_PATTERNS), re.IGNORECASE)

    def other_text_length(body):
        """Characters left once the lines mentioning the external-email warning are removed."""
        if not isinstance(body, str):
            return 0
        kept = [ln for ln in body.splitlines() if not warning_pattern.search(ln)]
        return len(re.sub(r"\s+", " ", " ".join(kept)).strip())

    # Only system (no-reply) senders count as warnings. Messages from company colleagues that
    # carry the external-email banner are real replies, even short ones like "Noted, will check".
    warning = matches(text, EXTERNAL_WARNING_PATTERNS) & no_reply_sender
    out_of_office = matches(text, OUT_OF_OFFICE_PATTERNS)

    result = np.select([failure, warning, out_of_office],
                       ["Delivery failure", "External-email warning", "Out of office / auto-reply"],
                       default="")
    result = pd.Series(result, index=msgs.index).where(inbound & (result != ""))
    return result


# ---------------------------------------------------------------- tickets

def build_ticket_table():
    tickets = read_raw("tickets")
    forms = read_raw("ticket_forms")
    groups = read_raw("groups")
    orgs = read_raw("organizations")
    fields = read_raw("ticket_fields")
    options = read_raw("ticket_field_options")
    values = read_raw("ticket_custom_values")

    t = (tickets
         .merge(forms, on="ticket_form_id", how="left")
         .merge(groups, on="group_id", how="left")
         .merge(orgs, on="organization_id", how="left"))
    t["created_at"] = t["created_at"].dt.tz_convert(TIMEZONE)
    t["updated_at"] = t["updated_at"].dt.tz_convert(TIMEZONE)
    t = t.rename(columns={"created_at": "ticket_created_at", "updated_at": "ticket_updated_at",
                          "status": "ticket_status", "subject": "ticket_subject"})

    if values.empty:
        return t

    # Make custom field values readable: field titles as column names,
    # dropdown codes (e.g. "home_delivery") replaced by their display names
    v = values.merge(fields[["field_id", "title", "type"]], on="field_id", how="left")
    option_names = {(r.field_id, r.option_value): r.option_name
                    for r in options.dropna(subset=["option_value"]).itertuples()}

    def readable(row):
        if row.type == "multiselect":
            parts = [p.strip() for p in row.value.split(";")]
            return "; ".join(option_names.get((row.field_id, p), p) for p in parts)
        return option_names.get((row.field_id, row.value), row.value)

    v["value"] = [readable(r) for r in v.itertuples()]
    v["title"] = v["title"].fillna("field " + v["field_id"].astype(str))
    # if two fields share a title, add the field id to keep them apart
    dup_titles = fields["title"][fields["title"].duplicated(keep=False)].unique()
    v["column"] = np.where(v["title"].isin(dup_titles),
                           v["title"] + " (" + v["field_id"].astype(str) + ")", v["title"])
    v.loc[v["column"].isin(t.columns), "column"] += " (field)"

    wide = v.pivot_table(index="ticket_id", columns="column", values="value", aggfunc="first")
    wide.columns.name = None
    return t.merge(wide.reset_index(), on="ticket_id", how="left")


# ---------------------------------------------------------------- side conversations

def build_tables():
    tickets = build_ticket_table()
    events = read_raw("side_convo_events")
    events["created_at"] = events["created_at"].dt.tz_convert(TIMEZONE)

    # ---- messages: one row per create/reply event
    msgs = events[events["event_type"].isin(["create", "reply"])].copy()
    msgs["sender_email"] = msgs["from_email"].fillna(msgs["actor_email"]).str.strip().str.lower()
    # the CS team: anyone who started a side conversation
    CS_SENDERS.update(msgs.loc[msgs["event_type"] == "create", "sender_email"].dropna())
    msgs["direction"] = np.select(
        [msgs["sender_email"].isna(), msgs["sender_email"].isin(CS_SENDERS)],
        ["unknown", "outbound (CS)"],
        default="inbound (other party)")
    msgs["auto_reply_type"] = detect_auto_replies(msgs)
    msgs["is_auto_reply"] = msgs["auto_reply_type"].notna()
    msgs["month"] = msgs["created_at"].dt.strftime("%Y-%m")
    msgs = msgs.sort_values(["side_conversation_id", "created_at"])

    # ---- latest open/closed state per conversation
    updates = events[(events["event_type"] == "update") & events["state_update"].notna()]
    latest_state = updates.sort_values("created_at").groupby("side_conversation_id")["state_update"].last()

    # ---- conversations: one row per side conversation
    def summarise(g):
        outbound = g[g["direction"] == "outbound (CS)"]
        all_inbound = g[g["direction"] == "inbound (other party)"]
        inbound = all_inbound[~all_inbound["is_auto_reply"]]  # genuine replies only
        first_out = outbound["created_at"].min() if len(outbound) else pd.NaT
        first_reply = (inbound.loc[inbound["created_at"] > first_out, "created_at"].min()
                       if pd.notna(first_out) else pd.NaT)
        # who sent that first genuine reply (email address and display name)
        first_reply_by, first_reply_name = None, None
        if pd.notna(first_reply):
            r = inbound[inbound["created_at"] == first_reply].iloc[0]
            first_reply_by = r["sender_email"]
            first_reply_name = r["from_name"]

        # who the conversation is with: external recipients of the company's first message,
        # otherwise the first external sender
        external = []
        if len(outbound):
            external = [e for e in split_emails(outbound.iloc[0]["to_emails"]) if is_counterparty(e)]
        if not external and len(inbound):
            external = [inbound.iloc[0]["sender_email"]]

        has_create = (g["event_type"] == "create").any()
        if not has_create:
            status = "Started before extract window"
        elif pd.isna(first_out):
            status = "No CS message found"
        elif pd.isna(first_reply):
            types = set(all_inbound["auto_reply_type"].dropna())
            if "Delivery failure" in types:
                status = "Delivery failed"
            elif types:
                status = "Auto-reply only"
            else:
                status = "No reply yet"
        else:
            status = "Replied"

        return pd.Series({
            "ticket_id": g["ticket_id"].iloc[0],
            "subject": g["subject"].dropna().iloc[0] if g["subject"].notna().any() else None,
            "started_at": g["created_at"].min(),
            "has_create_event": has_create,
            "first_cs_message_at": first_out,
            "first_reply_at": first_reply,
            "first_reply_by": first_reply_by,
            "first_reply_name": first_reply_name,
            "response_status": status,
            "message_count": len(g),
            "cs_messages": len(outbound),
            "other_party_messages": len(inbound),
            "auto_replies": int(all_inbound["is_auto_reply"].sum()),
            "other_party_emails": "; ".join(external),
            "primary_email": external[0] if external else None,
        })

    convos = msgs.groupby("side_conversation_id").apply(summarise, include_groups=False).reset_index()

    # keep only conversations whose first CS message falls inside the reporting period
    settings_path = RAW_DIR / "extract_settings.json"
    if settings_path.exists():
        settings = json.loads(settings_path.read_text())
        period_start = pd.Timestamp(settings["report_start"], tz=TIMEZONE)
        period_end = pd.Timestamp(settings["report_end"], tz=TIMEZONE) + pd.Timedelta(days=1)
        in_period = (convos["has_create_event"] & (convos["started_at"] >= period_start)
                     & (convos["started_at"] < period_end))
        before = (convos["started_at"] < period_start) | ~convos["has_create_event"]
        print(f"Reporting period {settings['report_start']} to {settings['report_end']}: "
              f"keeping {in_period.sum():,} side conversations; leaving out {before.sum():,} started earlier "
              f"and {(~in_period & ~before).sum():,} started after the period")
        convos = convos[in_period].copy()
        msgs = msgs[msgs["side_conversation_id"].isin(convos["side_conversation_id"])]
        events = events[events["side_conversation_id"].isin(convos["side_conversation_id"])]
    convos["first_response_hours"] = (
        (convos["first_reply_at"] - convos["first_cs_message_at"]).dt.total_seconds() / 3600
    ).round(2)
    convos.loc[convos["response_status"] != "Replied", "first_response_hours"] = np.nan
    convos["state"] = convos["side_conversation_id"].map(latest_state).fillna("open")
    convos["month"] = convos["started_at"].dt.strftime("%Y-%m")
    convos["counterparty"] = convos["primary_email"].map(counterparty_key).fillna("(no recipient found)")
    convos["party_type"] = convos["primary_email"].map(party_type)

    vendor_list = load_vendor_list()
    convos["vendor_id"] = None
    if vendor_list:
        email_map, domain_map = vendor_list
        matched = convos["other_party_emails"].map(lambda t: match_vendor(t, email_map, domain_map))
        convos["vendor_id"] = matched.str[0]
        convos["vendor"] = matched.str[1]
        convos["vendor_source"] = matched.str[2]
        # anyone on the vendor list is an external party, whatever their email domain
        convos.loc[convos["vendor"].notna(), "party_type"] = "External"
        unmatched = convos["vendor"].isna()
        convos.loc[unmatched, "vendor"] = convos.loc[unmatched, "counterparty"]
        convos.loc[unmatched, "vendor_source"] = "email domain (not on vendor list)"
    else:
        convos["vendor"] = convos["counterparty"]
        convos["vendor_source"] = "email domain"
    convos.loc[convos["party_type"] != "External", ["vendor", "vendor_id", "vendor_source"]] = None

    # attach ticket dimensions
    ticket_dims = ["ticket_id", "ticket_created_at", "ticket_status", "channel",
                   "form_name", "group_name", "org_name"]
    convos = convos.merge(tickets[[c for c in ticket_dims if c in tickets.columns]],
                          on="ticket_id", how="left")
    msgs = msgs.merge(convos[["side_conversation_id", "party_type", "vendor_id", "vendor", "counterparty"]],
                      on="side_conversation_id", how="left")
    msgs = msgs.merge(tickets, on="ticket_id", how="left")
    return msgs, convos, events


# ---------------------------------------------------------------- outputs

def write_counterparty_list(convos, msgs):
    by_party = (convos.groupby("counterparty", dropna=False)
                .agg(party_type=("party_type", "first"),
                     conversations=("side_conversation_id", "nunique"),
                     tickets=("ticket_id", "nunique"),
                     replied=("response_status", lambda s: (s == "Replied").sum()),
                     median_first_response_hours=("first_response_hours", "median"),
                     vendor_id=("vendor_id", "first"),
                     vendor_name=("vendor", "first"),
                     vendor_source=("vendor_source", "first"))
                .reset_index()
                .sort_values("conversations", ascending=False))
    by_party["median_first_response_hours"] = by_party["median_first_response_hours"].round(1)
    not_on_list = by_party[(by_party["party_type"] == "External")
                           & ~by_party["vendor_source"].fillna("").str.startswith("vendor list")]

    by_email = (convos.groupby("primary_email", dropna=False)
                .agg(counterparty=("counterparty", "first"),
                     conversations=("side_conversation_id", "nunique"),
                     last_seen=("started_at", "max"))
                .reset_index()
                .sort_values("conversations", ascending=False))
    by_email["last_seen"] = by_email["last_seen"].dt.tz_localize(None)

    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / "counterparty_list.xlsx"
    with pd.ExcelWriter(path) as writer:
        by_party.to_excel(writer, sheet_name="By domain", index=False)
        by_email.to_excel(writer, sheet_name="By email", index=False)
        not_on_list.to_excel(writer, sheet_name="External not on vendor list", index=False)
    return path, by_party


def main():
    # optional: --raw <folder> --out <folder>, e.g. to reprocess a backed-up period
    global RAW_DIR, PROCESSED_DIR
    for flag in ("--raw", "--out"):
        if flag in sys.argv:
            i = sys.argv.index(flag)
            if i + 1 >= len(sys.argv):
                sys.exit(f"Give a folder after {flag}")
            folder = Path(sys.argv[i + 1])
            folder = folder if folder.is_absolute() else PROJECT_DIR / folder
            if flag == "--raw":
                RAW_DIR = folder
            else:
                PROCESSED_DIR = folder
    print(f"Reading raw data from: {RAW_DIR}")
    msgs, convos, events = build_tables()
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    msgs.to_parquet(PROCESSED_DIR / "sideconvo_messages.parquet", index=False)
    convos.to_parquet(PROCESSED_DIR / "sideconvo_conversations.parquet", index=False)
    list_path, by_party = write_counterparty_list(convos, msgs)

    print("\n" + "=" * 64)
    print("TRANSFORM SUMMARY")
    print("=" * 64)
    print(f"Messages:            {len(msgs):,}")
    print(msgs["direction"].value_counts().to_string())
    print(f"\nSide conversations:  {len(convos):,}")
    print(convos["response_status"].value_counts().to_string())

    print("\nAutomatic replies detected (not counted as replies):")
    auto = msgs["auto_reply_type"].value_counts()
    print(auto.to_string() if len(auto) else "   none")

    print(f"\nCS team members detected (people who started side conversations): {len(CS_SENDERS):,}")

    print("\nBy party type (first response time in calendar hours):")
    by_type = (convos.groupby("party_type")
               .agg(conversations=("side_conversation_id", "size"),
                    replied=("response_status", lambda s: (s == "Replied").sum()),
                    median_hours=("first_response_hours", "median"),
                    average_hours=("first_response_hours", "mean"))
               .round(1).sort_values("conversations", ascending=False))
    print(by_type.to_string())

    # Check: who starts side conversations? These should almost all be company domains.
    starters = events[events["event_type"] == "create"]
    starter_domains = starters["from_email"].fillna(starters["actor_email"]).map(domain_of)
    print("\nWho starts side conversations (sender domain of first message) - should be the company:")
    for d, n in starter_domains.value_counts().head(8).items():
        flag = "" if is_internal(f"x@{d}") else "   <-- not in INTERNAL_DOMAINS"
        print(f"   {str(d):<35} {n:,}{flag}")

    ext = convos[convos["party_type"] == "External"]
    on_list = ext["vendor_source"].fillna("").str.startswith("vendor list")
    if on_list.any():
        print(f"\nVendor list matching: {on_list.sum():,} of {len(ext):,} external side conversations "
              f"matched ({on_list.mean():.0%}); {ext.loc[on_list, 'vendor'].nunique():,} vendors")
        print(ext["vendor_source"].value_counts().to_string())

    print("\nTop 10 external counterparties by number of side conversations:")
    ext = by_party[by_party["party_type"] == "External"]
    top = ext.head(10)[["counterparty", "vendor_name", "conversations", "replied", "median_first_response_hours"]]
    print(top.to_string(index=False))

    print(f"\nSaved: {PROCESSED_DIR / 'sideconvo_messages.parquet'}")
    print(f"       {PROCESSED_DIR / 'sideconvo_conversations.parquet'}")
    print(f"       {list_path}")


if __name__ == "__main__":
    main()
