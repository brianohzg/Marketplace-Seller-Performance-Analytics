r"""
Publish Power BI-ready data to a SharePoint folder (synced to this PC by OneDrive).

Two modes:
  python src\publish.py --history   ONE file for a past period (up to HISTORY_UP_TO):
        conversations_history_YYYY-MM_to_YYYY-MM.parquet
  python src\publish.py --history --source data\archive_2026-04_to_2026-07\processed
        the same, reading processed data from another folder (e.g. a backup)
  python src\publish.py             one file per month (the normal monthly run):
        conversations_YYYY-MM.parquet
     A monthly run replaces the months it contains, leaves older months alone, and
     skips any month already inside a history file, so nothing is counted twice.
Files go to <PBI_FOLDER>\conversations. Power BI (SharePoint Folder connector)
combines every file in that folder.

What goes to SharePoint: one row per side conversation, with the same fields as the
Conversations sheet of the Excel report (vendor, timings, status, response time, ticket
details, subject, other-party emails). Message text and the ticket's customer fields
(Raw_Data) are not included. Set INCLUDE_EMAILS_AND_SUBJECTS = False to also leave
out subjects and individual email addresses.

Run from the project folder:   python src\publish.py
In Jupyter:                    %run src/publish.py
"""

import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

# ======================= SETTINGS YOU CAN CHANGE =======================
# The SharePoint folder as it appears in File Explorer after you click "Sync"
# (or "Add shortcut to My files") in SharePoint. Copy the path from the address bar.
PBI_FOLDER = r"C:\Users\<you>\<OneDrive synced SharePoint folder>"
# True: include ticket subject, other-party email addresses and organisation, as in the
# Conversations sheet. False: leave them out and mask personal email addresses.
INCLUDE_EMAILS_AND_SUBJECTS = True

# History mode: last month to include in the single history file. Later months are
# left for the monthly runs. None = include every month in the data.
HISTORY_UP_TO = "2026-06"
# =======================================================================

PROJECT_DIR = Path(__file__).resolve().parent.parent
PROCESSED_DIR = PROJECT_DIR / "data" / "processed"
PUBLIC_EMAIL_DOMAINS = {
    "gmail.com", "googlemail.com", "yahoo.com", "hotmail.com",
    "outlook.com", "live.com", "msn.com", "icloud.com", "me.com", "qq.com", "163.com", "126.com",
}

# Same order as the Conversations sheet, then a few extra columns used by the dashboard
COLUMNS = [
    "side_conversation_id", "ticket_id", "party_type", "vendor", "counterparty", "month",
    "started_at", "has_create_event", "first_cs_message_at", "first_reply_at", "auto_replies",
    "delivery_failures", "response_status", "first_response_hours", "message_count",
    "form_name", "group_name", "ticket_status", "channel", "org_name", "ticket_created_at",
    "subject", "state", "other_party_emails",
    # extras
    "vendor_id", "vendor_source", "on_vendor_list", "started_date", "cs_messages",
    "other_party_messages", "extracted_at", "first_reply_by", "first_reply_name",
]
SENSITIVE = ["subject", "other_party_emails", "org_name", "first_reply_by", "first_reply_name"]


def safe_counterparty(value):
    """Keep company domains; hide individual email addresses."""
    if not isinstance(value, str) or "@" not in value:
        return value
    domain = value.rsplit("@", 1)[1]
    if domain in PUBLIC_EMAIL_DOMAINS:
        return "(personal email address)"
    return "(Company colleague)" if any(domain.endswith(x) for x in ("example-company.com",)) else domain


def prepare(convos, msgs=None):
    df = convos.copy()
    if msgs is not None and "auto_reply_type" in msgs.columns:
        failures = (msgs[msgs["auto_reply_type"] == "Delivery failure"]
                    .groupby("side_conversation_id").size())
        df["delivery_failures"] = df["side_conversation_id"].map(failures).fillna(0).astype(int)
    # Local time without the time-zone tag, which Power BI reads cleanly
    for col in ("started_at", "first_cs_message_at", "first_reply_at", "ticket_created_at"):
        if col in df.columns:
            df[col] = pd.to_datetime(df[col]).dt.tz_localize(None)
    df["started_date"] = df["started_at"].dt.date
    df["month"] = df["started_at"].dt.to_period("M").dt.to_timestamp().dt.date
    if not INCLUDE_EMAILS_AND_SUBJECTS:
        df["counterparty"] = df["counterparty"].map(safe_counterparty)
        df = df.drop(columns=[c for c in SENSITIVE if c in df.columns])
    df["on_vendor_list"] = df["vendor_source"].fillna("").str.startswith("vendor list")
    if "vendor_id" not in df.columns:
        df["vendor_id"] = None
    df["vendor_id"] = df["vendor_id"].astype("string")
    df["form_name"] = df["form_name"].fillna("(no form)")
    df["extracted_at"] = pd.Timestamp(datetime.now()).floor("s")
    return df[[c for c in COLUMNS if c in df.columns]]


def source_dir():
    """data\\processed, or the folder given after --source."""
    if "--source" in sys.argv:
        i = sys.argv.index("--source")
        if i + 1 >= len(sys.argv):
            sys.exit("Give a folder after --source")
        folder = Path(sys.argv[i + 1])
        return folder if folder.is_absolute() else PROJECT_DIR / folder
    return PROCESSED_DIR


def main():
    conv_path = source_dir() / "sideconvo_conversations.parquet"
    if not conv_path.exists():
        sys.exit(f"Processed data not found: {conv_path}\nRun src\\transform.py first, or check the --source folder.")
    print(f"Reading {conv_path}")

    folder = Path(PBI_FOLDER)
    if "YOUR_NAME" in PBI_FOLDER or not folder.exists():
        sys.exit(f"SharePoint folder not found:\n   {PBI_FOLDER}\n"
                 "Set PBI_FOLDER at the top of src\\publish.py to the synced folder's path.")
    out_dir = folder / "conversations"
    out_dir.mkdir(exist_ok=True)

    msgs_path = conv_path.parent / "sideconvo_messages.parquet"
    msgs = pd.read_parquet(msgs_path, columns=["side_conversation_id", "auto_reply_type"]) \
        if msgs_path.exists() else None
    df = prepare(pd.read_parquet(conv_path), msgs)
    df["_ym"] = pd.to_datetime(df["month"]).dt.strftime("%Y-%m")

    if "--history" in sys.argv:
        publish_history(df, out_dir)
    else:
        publish_monthly(df, out_dir)

    files = sorted(p.name for p in out_dir.glob("conversations_*.parquet"))
    print(f"\nFiles now in the folder ({len(files)}):")
    for name in files:
        print(f"   {name}")
    print("OneDrive uploads the files to SharePoint; then refresh the Power BI report.")


def history_months(out_dir):
    """Months already covered by history files in the folder."""
    covered = set()
    for p in out_dir.glob("conversations_history_*_to_*.parquet"):
        first, last = p.stem.replace("conversations_history_", "").split("_to_")
        covered.update(pd.period_range(first, last, freq="M").strftime("%Y-%m"))
    return covered


def write(part, path):
    try:
        part.drop(columns="_ym").to_parquet(path, index=False, coerce_timestamps="ms",
                                            allow_truncated_timestamps=True)
    except PermissionError:
        sys.exit(f"Could not write {path.name}: it is open or being synced. Close it and run again.")


def publish_history(df, out_dir):
    part = df[df["_ym"] <= HISTORY_UP_TO] if HISTORY_UP_TO else df
    if part.empty:
        sys.exit(f"No side conversations up to {HISTORY_UP_TO}.")
    first, last = part["_ym"].min(), part["_ym"].max()
    left_out = sorted(set(df["_ym"]) - set(part["_ym"]))
    path = out_dir / f"conversations_history_{first}_to_{last}.parquet"
    write(part, path)
    print(f"History file: {path.name}  ({len(part):,} side conversations, {first} to {last})")
    if left_out:
        print(f"   Left for monthly runs: {', '.join(left_out)}")
    # remove monthly files now covered by the history file, so nothing is counted twice
    for p in out_dir.glob("conversations_????-??.parquet"):
        ym = p.stem.replace("conversations_", "")
        if first <= ym <= last:
            p.unlink()
            print(f"   Removed {p.name} (now inside the history file)")


def publish_monthly(df, out_dir):
    covered = history_months(out_dir)
    print(f"Publishing {len(df):,} side conversations to {out_dir}")
    for ym, part in df.groupby("_ym"):
        path = out_dir / f"conversations_{ym}.parquet"
        if ym in covered:
            print(f"   {ym}: skipped, already in a history file")
            continue
        action = "replaced" if path.exists() else "added"
        write(part, path)
        print(f"   {path.name:<34} {len(part):>6,} rows  ({action})")


if __name__ == "__main__":
    main()
