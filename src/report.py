r"""
Build the Excel side-conversation report from data\processed.

Sheets (all numbers are live Excel formulas, so corrections flow through):
  Overview         totals by party type (External, Internal (Company), strategic partner)
  By_Vendor        one row per external vendor
  Vendor_by_Month  each vendor's volume and median response time per month
  By_Ticket_Form   external side conversations by ticket form
  By_Month         external side conversations by month
  Conversations    one row per side conversation; dates, status and response
                   hours are formulas that read Raw_Data
  Raw_Data         one row per side-conversation message, as extracted from Zendesk

Run from the project folder:   python src\report.py
In Jupyter:                    %run src/report.py
"""

import re
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

# ======================= SETTINGS YOU CAN CHANGE =======================
BODY_MAX_CHARS = 1000      # message text is shortened to this length in Raw_Data
# =======================================================================

PROJECT_DIR = Path(__file__).resolve().parent.parent
PROCESSED_DIR = PROJECT_DIR / "data" / "processed"
OUTPUT_DIR = PROJECT_DIR / "output"

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")   # pale yellow = cells you may correct
TITLE_FONT = Font(name=FONT, bold=True, size=14)
NOTE_FONT = Font(name=FONT, italic=True, size=9, color="595959")
DATE_FMT = "yyyy-mm-dd hh:mm"
HOURS_FMT = "0.0"
PCT_FMT = "0.0%"
MONTH_FMT = "mmm yyyy"

STATUSES = ["Replied", "No reply yet", "Delivery failed", "Auto-reply only",
            "Started before extract window"]

# ---------------------------------------------------------------- helpers


def clean(value):
    """Convert a pandas value into something openpyxl can write."""
    if value is None:
        return None
    if isinstance(value, float) and np.isnan(value):
        return None
    if value is pd.NaT:
        return None
    if isinstance(value, pd.Timestamp):
        if pd.isna(value):
            return None
        value = value.floor("us")
        return value.tz_localize(None).to_pydatetime() if value.tzinfo else value.to_pydatetime()
    if isinstance(value, (np.bool_, bool)):
        return bool(value)
    if isinstance(value, np.integer):
        return int(value)
    if isinstance(value, np.floating):
        return None if np.isnan(value) else float(value)
    if pd.api.types.is_scalar(value) and pd.isna(value):
        return None
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)[:32000]
    return value


def write_table(ws, df, start_row=1, date_cols=(), input_cols=()):
    """Write a DataFrame as plain values (text starting with '=' stays text)."""
    for c, name in enumerate(df.columns, start=1):
        cell = ws.cell(row=start_row, column=c, value=name)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for r, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for c, value in enumerate(row, start=1):
            v = clean(value)
            cell = ws.cell(row=r, column=c)
            cell.value = v
            if isinstance(v, str) and v.startswith("="):
                cell.data_type = "s"
    for name in date_cols:
        col = list(df.columns).index(name) + 1
        for r in range(start_row + 1, start_row + 1 + len(df)):
            ws.cell(row=r, column=col).number_format = DATE_FMT
    for name in input_cols:
        col = list(df.columns).index(name) + 1
        for r in range(start_row + 1, start_row + 1 + len(df)):
            ws.cell(row=r, column=col).fill = INPUT_FILL


def header_row(ws, row, headers, widths=None):
    for c, name in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c, value=name)
        cell.font, cell.fill = HEADER_FONT, HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="center")
    if widths:
        for c, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c)].width = w


def title(ws, text, notes):
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    for i, note in enumerate(notes, start=2):
        ws.cell(row=i, column=1, value=note).font = NOTE_FONT


def month_dates(convos):
    """Months as real dates (1st of month), so Excel compares them exactly."""
    return [datetime.strptime(m, "%Y-%m") for m in sorted(convos["month"].dropna().unique())]


# ---------------------------------------------------------------- sheets


def build_raw_data(wb, msgs):
    ws = wb.create_sheet("Raw_Data")
    first = ["side_conversation_id", "event_id", "ticket_id", "event_type", "created_at", "month",
             "direction", "is_auto_reply", "auto_reply_type", "sender_email", "from_name", "to_emails",
             "party_type", "vendor", "counterparty", "subject", "body", "via"]
    drop = {"state_update", "subject_update"}
    rest = [c for c in msgs.columns if c not in first and c not in drop]
    df = msgs[[c for c in first if c in msgs.columns] + rest].copy()
    df["body"] = df["body"].fillna("").str.slice(0, BODY_MAX_CHARS)
    df = df.sort_values(["side_conversation_id", "created_at"])
    date_cols = [c for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]
    write_table(ws, df, date_cols=date_cols, input_cols=["is_auto_reply"])
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    for c, name in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(c)].width = 40 if name in ("body", "to_emails", "subject") else 18
    ws["H1"].comment = Comment("Yellow cells: change TRUE/FALSE if a message is wrongly (un)flagged "
                               "as an automatic reply. The Conversations sheet recalculates.", "Report")
    cols = {name: get_column_letter(i) for i, name in enumerate(df.columns, start=1)}
    last = len(df) + 1
    return {name: f"Raw_Data!${col}$2:${col}${last}" for name, col in cols.items()}


CONV_HEADERS = [
    "Side conversation ID", "Ticket ID", "Party type", "Vendor", "Counterparty", "Month started",
    "Started at", "Has create event", "First CS message at", "First genuine reply at",
    "Auto-replies", "Delivery failures", "Status", "First response (hours)", "Messages",
    "Ticket form", "Group", "Ticket status", "Channel", "Organisation", "Ticket created at",
    "Subject", "Open/closed", "Other party emails",
    "Ticket counted (vendor)", "Ticket counted (party type)", "Ticket counted (party type + month)",
]


def build_conversations(wb, convos, rd):
    ws = wb.create_sheet("Conversations")
    header_row(ws, 1, CONV_HEADERS)
    c = convos.sort_values("started_at").reset_index(drop=True)
    sc, typ, t, d = rd["side_conversation_id"], rd["event_type"], rd["created_at"], rd["direction"]
    auto, atype = rd["is_auto_reply"], rd["auto_reply_type"]
    OUT, IN = '"outbound (CS)"', '"inbound (other party)"'

    for i, row in enumerate(c.itertuples(index=False), start=2):
        values = {
            "A": row.side_conversation_id, "B": clean(row.ticket_id), "C": row.party_type,
            "D": clean(row.vendor), "E": row.counterparty,
            "P": clean(row.form_name) or "(no form)", "Q": clean(row.group_name),
            "R": clean(row.ticket_status), "S": clean(row.channel), "T": clean(row.org_name),
            "U": clean(row.ticket_created_at), "V": clean(row.subject), "W": row.state,
            "X": clean(row.other_party_emails),
        }
        for col, v in values.items():
            cell = ws[f"{col}{i}"]
            cell.value = v
            if isinstance(v, str) and v.startswith("="):
                cell.data_type = "s"
        for col in ("C", "D"):
            ws[f"{col}{i}"].fill = INPUT_FILL
        a = f"$A{i}"
        ws[f"F{i}"] = f"=DATE(YEAR(G{i}),MONTH(G{i}),1)"
        ws[f"F{i}"].number_format = MONTH_FMT
        ws[f"G{i}"] = f"=_xlfn.MINIFS({t},{sc},{a})"
        ws[f"H{i}"] = f'=COUNTIFS({sc},{a},{typ},"create")>0'
        ws[f"I{i}"] = (f'=IF(COUNTIFS({sc},{a},{d},{OUT})=0,"",'
                       f"_xlfn.MINIFS({t},{sc},{a},{d},{OUT}))")
        crit = f'{sc},{a},{d},{IN},{auto},FALSE,{t},">"&I{i}'
        ws[f"J{i}"] = f'=IF(I{i}="","",IF(COUNTIFS({crit})=0,"",_xlfn.MINIFS({t},{crit})))'
        ws[f"K{i}"] = f"=COUNTIFS({sc},{a},{d},{IN},{auto},TRUE)"
        ws[f"L{i}"] = f'=COUNTIFS({sc},{a},{atype},"Delivery failure")'
        ws[f"M{i}"] = (f'=IF(NOT(H{i}),"Started before extract window",IF(I{i}="","No CS message found",'
                       f'IF(J{i}<>"","Replied",IF(L{i}>0,"Delivery failed",'
                       f'IF(K{i}>0,"Auto-reply only","No reply yet")))))')
        ws[f"N{i}"] = f'=IF(M{i}="Replied",(J{i}-I{i})*24,"")'
        ws[f"O{i}"] = f"=COUNTIF({sc},{a})"
        ws[f"Y{i}"] = f"=IF(COUNTIFS($B$2:B{i},B{i},$D$2:D{i},D{i})=1,1,0)"
        ws[f"Z{i}"] = f"=IF(COUNTIFS($B$2:B{i},B{i},$C$2:C{i},C{i})=1,1,0)"
        ws[f"AA{i}"] = f"=IF(COUNTIFS($B$2:B{i},B{i},$C$2:C{i},C{i},$F$2:F{i},F{i})=1,1,0)"
        for col in ("G", "I", "J", "U"):
            ws[f"{col}{i}"].number_format = DATE_FMT
        ws[f"N{i}"].number_format = HOURS_FMT

    widths = [38, 10, 18, 24, 24, 10, 17, 9, 17, 17, 9, 9, 24, 11, 9, 24, 20, 11, 10, 20, 17, 40, 10, 36, 10, 10, 10]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:AA{len(c) + 1}"
    ws["C1"].comment = Comment("Yellow cells (Party type, Vendor) can be corrected by hand; "
                               "all summary sheets recalculate.", "Report")
    ws["J1"].comment = Comment("Earliest reply from the other party after CS's first message, "
                               "ignoring automatic replies (Raw_Data column is_auto_reply).", "Report")
    ws["Y1"].comment = Comment("Helper columns: 1 for the first row of each ticket within the group, "
                               "so tickets are counted once in the summaries.", "Report")

    last = len(c) + 1
    col_of = {h: get_column_letter(i) for i, h in enumerate(CONV_HEADERS, start=1)}
    return {h: f"Conversations!${col}$2:${col}${last}" for h, col in col_of.items()}, c


def metric_columns(ws, row, cv, crit):
    """Write the standard metric formulas for one summary row. crit = COUNTIFS-style criteria text."""
    status, hours = cv["Status"], cv["First response (hours)"]
    ws[f"B{row}"] = f"=COUNTIFS({crit})"
    for col, s in zip("DEFGH", STATUSES):
        ws[f"{col}{row}"] = f'=COUNTIFS({crit},{status},"{s}")'
    ws[f"I{row}"] = f'=IFERROR(D{row}/(B{row}-H{row}),"")'
    ws[f"I{row}"].number_format = PCT_FMT
    # median needs an array formula: MEDIAN(IF(conditions, hours))
    conds = crit_to_array(crit) + f'*({status}="Replied")'
    ws[f"J{row}"] = ArrayFormula(f"J{row}", f'=IFERROR(MEDIAN(IF({conds},{hours})),"")')
    ws[f"K{row}"] = f'=IFERROR(AVERAGEIFS({hours},{crit},{status},"Replied"),"")'
    for col in "JK":
        ws[f"{col}{row}"].number_format = HOURS_FMT


def crit_to_array(crit):
    """Turn 'range1,A5,range2,"External"' into '(range1=A5)*(range2="External")'."""
    parts = split_args(crit)
    return "*".join(f"({parts[i]}={parts[i + 1]})" for i in range(0, len(parts), 2))


def split_args(text):
    out, depth, cur, in_str = [], 0, "", False
    for ch in text:
        if ch == '"':
            in_str = not in_str
        if ch == "," and depth == 0 and not in_str:
            out.append(cur)
            cur = ""
            continue
        depth += ch == "(" and not in_str
        depth -= ch == ")" and not in_str
        cur += ch
    out.append(cur)
    return out


SUMMARY_HEADERS = ["{label}", "Side conversations", "Tickets", "Replied", "No reply yet",
                   "Delivery failed", "Auto-reply only", "Started before extract window",
                   "Reply rate", "Median first response (hours)", "Average first response (hours)"]
SUMMARY_WIDTHS = [30, 12, 10, 10, 10, 10, 10, 13, 10, 14, 14]
DEFINITIONS = ("Reply rate = Replied / (Side conversations - Started before extract window). "
               "Response time = calendar hours from CS's first message to the first genuine reply; "
               "automatic replies are ignored.")


def build_overview(wb, cv, convos, period):
    ws = wb.create_sheet("Overview", 0)
    title(ws, "Zendesk side conversations - response report",
          [f"Period: side conversations started {period}.  Generated {datetime.now():%Y-%m-%d %H:%M}.",
           DEFINITIONS,
           "Yellow cells in Conversations (Party type, Vendor) and Raw_Data (is_auto_reply) can be corrected; "
           "every number recalculates."])
    start = 6
    header_row(ws, start, [h.format(label="Party type") for h in SUMMARY_HEADERS], SUMMARY_WIDTHS)
    types = [t for t in ["External", "Internal (Company)", "Partner", "(no recipient found)"]
             if t in set(convos["party_type"])]
    for i, ptype in enumerate(types, start=start + 1):
        ws[f"A{i}"] = ptype
        metric_columns(ws, i, cv, f'{cv["Party type"]},A{i}')
        ws[f"C{i}"] = f'=SUMIFS({cv["Ticket counted (party type)"]},{cv["Party type"]},A{i})'
    tot = start + len(types) + 1
    ws[f"A{tot}"] = "Total"
    ws[f"A{tot}"].font = Font(name=FONT, bold=True)
    for col in "BDEFGH":
        ws[f"{col}{tot}"] = f"=SUM({col}{start + 1}:{col}{tot - 1})"
    ws[f"C{tot}"] = f'=SUMPRODUCT(({cv["Ticket ID"]}<>"")/COUNTIF({cv["Ticket ID"]},{cv["Ticket ID"]}&""))'
    ws[f"C{tot}"].comment = Comment("Distinct tickets overall (a ticket can appear under several party types).",
                                    "Report")
    ws[f"I{tot}"] = f'=IFERROR(D{tot}/(B{tot}-H{tot}),"")'
    ws[f"I{tot}"].number_format = PCT_FMT
    st, hr = cv["Status"], cv["First response (hours)"]
    ws[f"J{tot}"] = ArrayFormula(f"J{tot}", f'=IFERROR(MEDIAN(IF({st}="Replied",{hr})),"")')
    ws[f"K{tot}"] = f'=IFERROR(AVERAGEIFS({hr},{st},"Replied"),"")'
    for col in "JK":
        ws[f"{col}{tot}"].number_format = HOURS_FMT
    ws.freeze_panes = f"B{start + 1}"


def build_by_vendor(wb, cv, convos):
    ws = wb.create_sheet("By_Vendor")
    title(ws, "External parties by vendor", [DEFINITIONS,
          "Vendor = name from VendorEmail.xlsx when available, otherwise the email domain. "
          "Add a row here if you rename a vendor in Conversations."])
    start = 4
    header_row(ws, start, [h.format(label="Vendor") for h in SUMMARY_HEADERS], SUMMARY_WIDTHS)
    ext = convos[convos["party_type"] == "External"]
    vendors = ext["vendor"].value_counts().index.tolist()
    for i, vendor in enumerate(vendors, start=start + 1):
        ws[f"A{i}"] = vendor
        crit = f'{cv["Vendor"]},A{i},{cv["Party type"]},"External"'
        metric_columns(ws, i, cv, crit)
        ws[f"C{i}"] = f'=SUMIFS({cv["Ticket counted (vendor)"]},{crit})'
    ws.freeze_panes = f"B{start + 1}"
    ws.auto_filter.ref = f"A{start}:K{start + len(vendors)}"
    return vendors


def build_vendor_by_month(wb, cv, convos, vendors):
    ws = wb.create_sheet("Vendor_by_Month")
    months = month_dates(convos)
    title(ws, "External vendors by month", [
        "Left block: side conversations started in the month. "
        "Right block: median first response (hours) for replied conversations started in the month."])
    start = 4
    gap = len(months) + 1
    ws.cell(row=start - 1, column=2, value="Side conversations").font = Font(name=FONT, bold=True)
    ws.cell(row=start - 1, column=2 + gap, value="Median first response (hours)").font = Font(name=FONT, bold=True)
    headers = ["Vendor"] + months + [""] + months
    header_row(ws, start, headers)
    for c in range(2, len(headers) + 1):
        ws.cell(row=start, column=c).number_format = MONTH_FMT
    ws.column_dimensions["A"].width = 30
    for i, vendor in enumerate(vendors, start=start + 1):
        ws[f"A{i}"] = vendor
        for j, month in enumerate(months):
            count_col = get_column_letter(2 + j)
            med_col = get_column_letter(2 + gap + j)
            m_ref = f"{count_col}${start}"
            crit = f'{cv["Vendor"]},$A{i},{cv["Party type"]},"External",{cv["Month started"]},{m_ref}'
            ws[f"{count_col}{i}"] = f"=COUNTIFS({crit})"
            conds = (f'({cv["Vendor"]}=$A{i})*({cv["Party type"]}="External")*'
                     f'({cv["Month started"]}={med_col}${start})*({cv["Status"]}="Replied")')
            ws[f"{med_col}{i}"] = ArrayFormula(f"{med_col}{i}",
                                               f'=IFERROR(MEDIAN(IF({conds},{cv["First response (hours)"]})),"")')
            ws[f"{med_col}{i}"].number_format = HOURS_FMT
    ws.freeze_panes = f"B{start + 1}"


def build_simple_dimension(wb, name, heading, label, cv, values, dim_col, ticket_helper, label_fmt=None):
    ws = wb.create_sheet(name)
    title(ws, heading, [DEFINITIONS])
    start = 3
    header_row(ws, start, [h.format(label=label) for h in SUMMARY_HEADERS], SUMMARY_WIDTHS)
    for i, value in enumerate(values, start=start + 1):
        ws[f"A{i}"] = value
        if label_fmt:
            ws[f"A{i}"].number_format = label_fmt
        crit = f'{cv[dim_col]},A{i},{cv["Party type"]},"External"'
        metric_columns(ws, i, cv, crit)
        ws[f"C{i}"] = f'=SUMIFS({cv[ticket_helper]},{crit})'
    ws.freeze_panes = f"B{start + 1}"


# ---------------------------------------------------------------- main


def main():
    msgs_path = PROCESSED_DIR / "sideconvo_messages.parquet"
    conv_path = PROCESSED_DIR / "sideconvo_conversations.parquet"
    if not msgs_path.exists() or not conv_path.exists():
        sys.exit("Processed files not found. Run src\\transform.py first.")
    msgs = pd.read_parquet(msgs_path)
    convos = pd.read_parquet(conv_path)
    convos["form_name"] = convos["form_name"].fillna("(no form)")

    month_labels = sorted(convos["month"].dropna().unique())
    period = f"{month_labels[0]} to {month_labels[-1]}"
    print(f"Building report for side conversations started {period} ...")

    wb = Workbook()
    wb.remove(wb.active)
    wb._named_styles["Normal"].font = Font(name=FONT, size=10)

    print("   Raw_Data")
    rd = build_raw_data(wb, msgs)
    print("   Conversations")
    cv, _ = build_conversations(wb, convos, rd)
    print("   Summary sheets")
    build_overview(wb, cv, convos, period)
    vendors = build_by_vendor(wb, cv, convos)
    build_vendor_by_month(wb, cv, convos, vendors)
    ext = convos[convos["party_type"] == "External"]
    build_simple_dimension(wb, "By_Ticket_Form", "External side conversations by ticket form", "Ticket form",
                           cv, ext["form_name"].value_counts().index.tolist(), "Ticket form",
                           "Ticket counted (party type)")
    build_simple_dimension(wb, "By_Month", "External side conversations by month", "Month",
                           cv, month_dates(convos), "Month started", "Ticket counted (party type + month)",
                           label_fmt=MONTH_FMT)
    order = ["Overview", "By_Vendor", "Vendor_by_Month", "By_Ticket_Form", "By_Month", "Conversations", "Raw_Data"]
    wb._sheets = [wb[n] for n in order]

    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / f"side_conversation_report_{month_labels[0]}_to_{month_labels[-1]}.xlsx"
    try:
        wb.save(path)
    except PermissionError:
        sys.exit(f"Could not save {path.name}. Close it in Excel and run again.")

    # Python check figures, to compare against the Excel Overview once it has calculated
    replied = ext[ext["response_status"] == "Replied"]["first_response_hours"]
    print("\nCheck figures (External), should match the Overview sheet:")
    print(f"   Side conversations: {len(ext):,}   Replied: {len(replied):,}   "
          f"Median hours: {replied.median():.1f}   Average hours: {replied.mean():.1f}")
    print(f"\nSaved: {path}")
    print("Open it in Excel; formulas calculate on opening (this can take a few seconds).")


if __name__ == "__main__":
    main()
