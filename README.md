# Marketplace-Seller-Performance-Analytics
An end-to-end analytics pipeline and Power BI dashboard, built in my day job at an e-commerce marketplace, that tracks two seller metrics the business previously could not see: **Out-of-Stock (OOS) cases** and **seller response time**. It pulls Customer Service cases and escalations from the Zendesk API, profiles the customer cases caused by stock-outs and other seller-side issues, measures how quickly sellers and internal business units (BUs) reply, and publishes the results to a shared Power BI report that refreshes itself. Together, OOS and responsiveness are the first working metrics of a wider **Seller Health** framework I am building to profile and manage marketplace sellers.

---

## Disclaimer
This project was built on live company data as part of my role in Marketplace Performance and Customer Experience Insights.
- **No confidential data is shared.** The raw data, the Power BI file (.pbix) and the semantic model cannot be published because they contain commercially sensitive and personal information.
- **The organisation is anonymised.** The company name, its strategic partner, internal mailboxes, domains and folder paths have been removed or replaced with generic placeholders.
- **Dashboards are redrawn, not screenshots.** Every dashboard image in this README was recreated with the same layout as the live report, but with **fictional numbers and dates**. The layout, visuals and logic are real; the figures are not.
- **Names are replaced.** Sellers, seller IDs, people and ticket form names are replaced with generic labels (for example "Seller 01", "V1041", "Responder A"), and business units are relabelled BU A to BU G.
- **Figures are for illustration only.** They should not be used to infer anything about any seller, colleague or organisation.

## Data Privacy Note
To comply with the organisation's data governance standards:
- **Credentials stay local:** Zendesk OAuth credentials live only in a local `.env` file, which is excluded from the repository. A blank `.env.example` shows the format.
- **Least-privilege access:** The pipeline uses a read-only OAuth client, which also replaced a legacy API token being retired by Zendesk.
- **No message text in the dashboard:** Only timings, counts and party labels reach Power BI. Email bodies are read only to detect automatic replies, inside the local pipeline.
- **Controlled sharing:** The report is shared with named colleagues through a workspace link, not published to the web. Pages that name colleagues are limited to the people who need them.
- **Code is genericised:** Company domains, mailbox addresses and SharePoint paths in `src/` and `powerbi/` are placeholders.

---

## Competency Showcase
This project demonstrated:
- **Technical skills:** REST API integration with OAuth 2.0 (client credentials), incremental (cursor-based) data extraction, rate-limit handling, data cleaning and rule-based classification in pandas, entity matching (email and domain), Parquet data engineering, star-schema data modelling, DAX (time intelligence, fiscal calendars, dynamic titles, conditional formatting), and automated refresh from SharePoint.
- **Tools:** Python (requests, pandas, pyarrow, openpyxl), Jupyter, Zendesk API, SharePoint / OneDrive, Power BI (Power Query, DAX, Power BI Service), Excel.
- **Business impact:** A seller-level view of OOS cases that identifies repeat offenders, a single, trusted measure of seller and BU responsiveness, a monthly and quarterly benchmark that sellers can be held to, visibility of individual slow escalations, and a foundation for the Seller Health scorecard.

### Note
To keep this README readable, it does not cover every step and document in the actual project. Other work completed includes:
- Stakeholder documentation for each dashboard page (definitions, logic and worked examples), in Word and online
- An Excel version of the report with live formulas, for colleagues without Power BI
- Data-quality checks run after every extract (match rates, automatic-reply counts, who starts conversations)
- Migration of Zendesk access from a legacy API token to OAuth ahead of the token retirement

---

## Repository Structure
```
.
├── images/                      # Dashboard pages redrawn with fictional data
├── powerbi/
│   └── measures.dax             # Power Query, Calendar table, calculated columns and DAX measures
├── src/
│   ├── extract.py               # Zendesk API extraction (OAuth, incremental export, retries)
│   ├── transform.py             # Builds message and conversation tables, response times, vendor matching
│   ├── report.py                # Excel report with live formulas
│   ├── publish.py               # Writes monthly Parquet files to the SharePoint folder for Power BI
│   └── test_zendesk_oauth.py    # One-off check that the OAuth client works
├── main.py                      # Runs extract → transform → report → publish in one command
├── requirements.txt
├── .env.example                 # Credential template (the real .env is never committed)
└── README.md
```
The Power BI file (.pbix), the data and the vendor master list are not included for confidentiality reasons.

## Overview
The marketplace sells products from several hundred third-party sellers. Unlike many marketplaces, its sellers do not work through a seller management tool or seller portal. Stock updates, order confirmations and issue handling happen outside the platform, mostly by email. The platform therefore captures very few data points on how sellers actually perform, and there was no way to pinpoint the sellers who repeatedly caused problems for customers.

This project builds that visibility for the two seller behaviours that hurt customers most.

**1. Out-of-Stock (OOS).** With no live stock feed from sellers, a stock-out usually comes to light only after a customer has ordered and paid. The result is a cancellation, a refund and a customer who may not come back. Each case was logged one by one in Zendesk, so nobody could see which sellers, BUs or fulfilment types (dropship or non-dropship) were behind them, or whether the problem was growing. The OOS view brings these cases together by seller, BU, reason and month, so repeat offenders stand out.

**2. Seller response time.** When a customer raises an issue (a late delivery, a defective item, a refund), Customer Service (CS) often needs help from someone else. They open a **side conversation** in Zendesk: an email thread attached to the customer's ticket, sent to the seller, an internal business unit or a strategic partner. How quickly that party replies decides how quickly the customer gets an answer. Until this project, nobody could see it. Response times lived inside thousands of email threads, with no consistent definition and no way to compare sellers or BUs.

This project turns both signals into one question with a clear answer each month: **which sellers keep letting our customers down, through stock-outs or slow replies, and is it getting better?**

### Where this fits: the Seller Profiling Framework
Seller response time is one metric in a four-pillar framework for profiling sellers. This repository delivers the **Customer Service & Responsiveness** metrics and the first **Logistics & Fulfilment** metric, OOS.

```mermaid
flowchart TB
    F["Seller Profiling Framework"]:::root
    F --> P1["1. Operational Fulfilment Model<br/>How we work together"]:::pillar
    F --> P2["2. Strategic Positioning & Merchant Type<br/>Who they are"]:::pillar
    F --> P3["3. Commercial Impact Tier<br/>What they bring"]:::pillar
    F --> P4["4. Seller Health<br/>How healthy they are"]:::health
    P1 --> A1["Non-dropship<br/>In-house / consignment / warehoused"]:::item
    A1 ~~~ A2["Dropship<br/>Direct vendor dispatch"]:::item
    A2 ~~~ A3["Hybrid<br/>Core warehoused + long-tail dropship"]:::item
    P2 --> B1["Brand / official distributor"]:::item
    B1 ~~~ B2["Multi-brand / departmental retailer"]:::item
    B2 ~~~ B3["Co-branded collections<br/>Partner exclusives"]:::item
    P3 --> C1["Tier 1: Key accounts<br/>Top ~20% of GMV / gross margin"]:::item
    C1 ~~~ C2["Tier 2: Core growth<br/>Middle ~30%"]:::item
    C2 ~~~ C3["Tier 3: Long tail<br/>Bottom ~50%, catalogue expanders"]:::item
    P4 --> D1["Logistics & fulfilment"]:::item
    D1 ~~~ D2["Customer service"]:::item
    D2 ~~~ D3["After sales"]:::item
    D3 ~~~ D4["Compliance & risk"]:::item
    classDef root fill:#0B2340,color:#fff,stroke:#0B2340
    classDef pillar fill:#E3F0FC,stroke:#2F7FD8,color:#123
    classDef health fill:#F3E5F5,stroke:#8E24AA,color:#4A148C
    classDef item fill:#F7F7F7,stroke:#CCCCCC,color:#222
```

**Seller Health metrics.** Highlighted boxes are delivered in this repository:

```mermaid
flowchart TB
    H["4. Seller Health<br/>How healthy they are"]:::health
    H --> L["Logistics & Fulfilment"]:::group
    H --> C["Customer Service & Responsiveness"]:::group
    H --> S["After Sales Customer Experience"]:::group
    H --> R["Compliance & Risk"]:::group
    L --> L1["Ship on time"]:::metric
    L1 ~~~ L2["Seller cancellation rate"]:::metric
    L2 ~~~ L3["OOS rate"]:::done
    L3 ~~~ L4["Delivery time (days)"]:::metric
    C --> C1["Response rate"]:::done
    C1 ~~~ C2["Response time"]:::done
    S --> S1["Item return rate"]:::metric
    S1 ~~~ S2["Item defective rate"]:::metric
    S2 ~~~ S3["Item review score"]:::metric
    R --> R1["Listing violations"]:::metric
    R1 ~~~ R2["Counterfeit"]:::metric
    classDef health fill:#F3E5F5,stroke:#8E24AA,color:#4A148C
    classDef group fill:#E8F5E9,stroke:#2E7D32,color:#1B5E20
    classDef metric fill:#F7F7F7,stroke:#CCCCCC,color:#222
    classDef done fill:#FFF3C4,stroke:#E0A800,color:#222,stroke-width:2px
```

## Business Problem
- **No seller data from the platform:** Sellers do not use a seller management tool, so there is no stock feed and no record of seller performance on the platform itself.
- **OOS invisible until a customer complains:** Stock-outs surfaced only as individual customer cases, with no view of which sellers caused them repeatedly.
- **No shared measure of responsiveness:** Sellers and BUs were described as "slow" or "fast" from memory, with no agreed definition of response time.
- **Data trapped in email threads:** Every escalation is a Zendesk side conversation. Thousands a month, with no built-in report on how long the other party took to answer.
- **Noisy signals:** Out-of-office replies, bounce-backs and email-system warnings look like replies and make sellers seem faster than they are.
- **Unclear ownership:** One thread can involve a seller, a BU and other teams in copy. It was not clear whose response time a delay belonged to.
- **Manual, one-off analysis:** Any previous view was a one-off extract that went stale immediately.

## Business Objectives
| # | Business Objective | Technical Approach | Success Measure |
| --- | --- | --- | --- |
| 1 | Measure how fast sellers reply to CS | Extract side conversations from the Zendesk API and compute first response time per conversation | One agreed definition, applied to every conversation |
| 2 | Compare sellers fairly over time | Match conversations to the vendor master list; benchmark by month and fiscal quarter | Most external conversations matched to a vendor ID |
| 3 | Hold internal BUs to the same standard | Identify BU escalation mailboxes and report them on their own page | BU response time, reply rate and trend per BU |
| 4 | Find the cases and people behind slow numbers | Record who sent the first reply; drill from BU to person to ticket | Every slow median traceable to individual escalations |
| 5 | Keep it current with no manual work | Publish monthly files to SharePoint; Power BI refreshes daily | Monthly update in one command; daily automatic refresh |

## Technical Approach & Deliverables

| Deliverable | What It Does | Business Value |
| --- | --- | --- |
| Zendesk extraction pipeline | Pulls side-conversation events, tickets, forms, groups and organisations through the Zendesk API using OAuth, with automatic token renewal and rate-limit retries. | Reliable, repeatable access to data that previously sat in email threads. |
| Response-time engine | Rebuilds each conversation, filters out automatic replies, and calculates first response time and the first responder. | One consistent, defensible definition of "how long did they take?" |
| Vendor matching | Matches recipients to the vendor master list by exact email, then by unique company domain. | Response times are reported against the seller's account, not a loose email address. |
| SharePoint publishing | Writes one Parquet file per month (plus a history file) to a synced SharePoint folder. | Power BI refreshes on its own every day; months are added without rebuilding the model. |
| Power BI semantic model | Star schema with a fiscal calendar and 40+ DAX measures for volumes, response times, targets, quarter and month comparisons. | One model serving the overview, seller, BU and responder views. |
| Dashboard pages | Overview, Seller Response Performance, BU Response Performance and OOS. | Managers can see who is slow, whether it is improving, and which cases to chase. |
| Stakeholder documentation | Definitions, calculation logic and worked examples for each page. | Business users can read and trust the numbers without asking the analyst. |

## Tools & Methods
- **Zendesk API:** Incremental side-conversation event export, ticket and lookup endpoints, OAuth 2.0 client-credentials flow
- **Python (requests, pandas, pyarrow, openpyxl, python-dotenv, truststore):** Extraction, transformation, rule-based classification, vendor matching, Excel report generation and Parquet publishing, run from Jupyter in a dedicated conda environment
- **SharePoint / OneDrive:** Synced folder as the hand-off point between the laptop pipeline and the Power BI Service
- **Power BI (Power Query, DAX, Power BI Service):** Folder-based Parquet ingestion, star-schema model, fiscal-year calendar, time intelligence, conditional formatting, scheduled refresh and workspace sharing
- **Excel:** Formula-driven version of the report for colleagues without Power BI access

## Dataset
- **Dataset not shared due to confidentiality.**
- **Source:** Zendesk side conversations attached to customer tickets, from April 2026 onwards, plus ticket attributes (form, group, status, channel, organisation) and the company's vendor master list.
- **Grain:**
  - **Messages table:** one row per side-conversation message (direction, sender, recipients, timestamp, automatic-reply flag)
  - **Conversations table:** one row per side conversation, which feeds Power BI
- **Party types:** External (sellers), Internal (company colleagues, including BU escalation mailboxes), Partner, and "no recipient found".
- **Data preparation:**
  - A 31-day look-back before each period and a 31-day reply window after it, so conversations that cross month boundaries are measured correctly
  - Detection of automatic messages (delivery failures, out-of-office replies, system warnings from no-reply senders)
  - Removal of company and partner addresses from the vendor list, so internal mailboxes are never treated as sellers
  - Vendor IDs that share one seller name merged into one seller
  - Timestamps converted to local time; months assigned by the date CS first wrote

## Analytical Methods and Steps

### 1. Data Flow: from Zendesk to Power BI
The pipeline runs on a company laptop once a month and hands data to Power BI through SharePoint. Power BI then refreshes on its own every day.

  <img width="750" alt="Data flow from Zendesk to Power BI" src="images/data_flow.png" />

**Monthly routine:** in the first week of each month, set the reporting period at the top of `extract.py` to the last two months and run `python main.py`. The second month is re-extracted so that late replies are captured.

### 2. Response-Time Logic: what counts as a reply?
Each side conversation gets **one** first response time: hours from CS's first message to the first **genuine** reply from anyone outside CS. Later replies and CS chasers do not reset the clock.

1. **Find CS's first message.** CS is anyone who has started a side conversation, which the pipeline detects automatically.
2. **Decide who the conversation is with.** This is the main recipient of CS's first message: a seller (matched to the vendor list), a BU escalation mailbox, a company colleague or a strategic partner.
3. **Skip automatic messages.** Delivery failures, out-of-office replies and email-system warnings from no-reply senders are tagged and ignored. A colleague's real reply that carries an "external email" banner still counts.
4. **Take the first genuine reply.** Its timestamp stops the clock, and its sender is recorded as the **Responder**.

| Status | Meaning |
| --- | --- |
| Replied | At least one genuine reply received |
| No reply yet | Nothing received yet |
| Auto-reply only | Only automatic messages received |
| Delivery failed | The email bounced and no one replied |
| Started before extract window | Excluded: CS's first message falls outside the data pulled |

**Worked example:**

| Time | Message | Counts? |
| --- | --- | --- |
| Mon 10:00 | CS emails the BU A escalation mailbox, copying another team | Clock starts |
| Mon 10:01 | Out-of-office reply from a colleague on leave | No, automatic |
| Mon 16:00 | CS sends a chaser | No, CS message |
| Tue 09:30 | A BU A colleague replies "Please proceed with exchange" | **Yes, first genuine reply** |
| Tue 11:00 | The copied team replies | No, not the first |

Result: BU A, first response time **23.5 hours**, within the 24-hour target.

**Design choices:**
- **Median over average:** a few escalations that wait weeks inflate the average. The median shows the typical experience, and the average is kept alongside to reveal the long tail.
- **Calendar hours:** nights and weekends count, because the customer is waiting through them too.
- **Minimum volume:** quarterly seller medians need at least 5 replies, so one slow email cannot rank a seller.

### 3. Semantic Model
A simple star schema: one fact table of side conversations, and a calendar dimension with an April–March fiscal year.

```mermaid
erDiagram
    CALENDAR ||--o{ CONVERSATIONS : "Date → started_date"
    CALENDAR {
        date Date PK
        date Month
        string Month_label
        int Month_sort
        string Fiscal_Quarter "FY26/27 Q1 = Apr–Jun"
        int Fiscal_Quarter_Sort
    }
    CONVERSATIONS {
        string side_conversation_id PK
        int ticket_id
        string party_type
        string vendor
        string vendor_id
        string counterparty
        string form_name
        datetime first_cs_message_at
        datetime first_reply_at
        number first_response_hours
        string response_status
        string first_reply_by
        string BU "calculated column"
        string Responder "calculated column"
    }
```

Measure groups (full definitions in [powerbi/measures.dax](powerbi/measures.dax)):

| Group | Examples | Purpose |
| --- | --- | --- |
| Core | Side Convos, Tickets, Replied, Reply Rate, Median FRT (h), Avg FRT (h) | Volumes and response times for any filter |
| Target | FRT Target (h) = 24, % Replied Within Target | Service-level view against a 24-hour target |
| Fixed quarters | Replies Q1 / Q2, Median Q1 (Apr–Jun) / Q2 (Jul–Sep), Median Change Q1 to Q2 | Seller benchmarking between fiscal quarters |
| Rolling months | Replies M-2 / M-1, Median M-2 / M-1, Median Change M-2 to M-1 | BU scorecard that moves forward automatically each month |
| Presentation | Change colours, ▲▼ format strings, dynamic titles, Responder BU | Readable tables and self-updating headings |

### 4. Dashboard Pages

#### Seller Response Overview
Headline volumes and response times across all parties, the monthly trend against the 24-hour target, the spread of wait times, and response times by ticket form.

  <img width="900" alt="Seller Response Overview (fictional data)" src="images/dashboard_overview.png" />

#### Seller Response Performance
Filtered to external sellers. It ranks the slowest sellers, shows each seller's median response time month by month as a heat map, and scores every seller on Q1 (Apr–Jun) vs Q2 (Jul–Sep): ▼ green means faster, ▲ red means slower.

  <img width="900" alt="Seller Response Performance (fictional data)" src="images/dashboard_seller_performance.png" />

#### BU Response Performance
Applies the same logic to escalations sent to the seven internal BU escalation mailboxes:
- Median and average by BU and by month, with a BU × month heat map
- A rolling **BU scorecard** that compares the latest month with the month before (M-1 vs M-2) and moves forward on its own
- **Escalation Responder by Ticket:** one row per escalation, slowest first, showing who replied first
- **Escalation Responder:** one row per person, with their reply count, median and average

  <img width="900" alt="BU Response Performance (fictional data)" src="images/dashboard_bu_performance.png" />

How to read the responder tables:
- A person with **1** reply shows the same median and average: it describes one case, not a pattern.
- A person with **many** replies and a high median is consistently slow and worth a conversation.
- A **low median with a high average** means mostly fast replies with a few long waits. Look those up in the ticket table.
- The first responder is not always from the BU. If CS copied another team and that team answered first, they appear as the responder.

#### OOS (Seller Health: Logistics & Fulfilment)
Customer cases caused by out-of-stock items and other seller-side issues, split by dropship and non-dropship, by BU and by reason, with a seller × BU breakdown. This is the first Logistics & Fulfilment metric in the Seller Health framework.

  <img width="900" alt="OOS dashboard (fictional data)" src="images/dashboard_oos.png" />

## Results & Recommendations
*All figures below are illustrative and match the fictional dashboards.*

### Key Insights
1. **Most replies are fast, but the tail is long.** The median reply arrives in under an hour, while the average is about 28 hours. A minority of conversations waiting days drives almost all of the delay customers feel.
2. **A small group of sellers accounts for the slowest responses.** The ten slowest sellers each have medians above two days. That is a short, actionable list for account managers.
3. **Quarter-on-quarter benchmarking exposes slipping sellers.** Several high-volume sellers slowed materially between Q1 and Q2, even though their reply rates stayed high.
4. **Internal BUs need the same discipline as sellers.** One BU's typical escalation sits just inside the 24-hour target, but its average is five times its median, driven by a few escalations left for weeks.
5. **Delays trace back to individuals and specific cases.** The responder tables show whether a slow BU median comes from one person's backlog or from a handful of hard cases.

### Business Impact
| Impact | Result |
| --- | --- |
| Visibility | Response time for every seller and BU, refreshed daily, where none existed before |
| Effort | Monthly update reduced to one command; no manual exports or spreadsheet merging |
| Accountability | Quarterly seller scorecard and monthly BU scorecard with clear ▲▼ movement |
| Data quality | Automatic messages excluded, so sellers can no longer look fast by auto-replying |
| Foundation | First live metrics of the Seller Health scorecard |

### Recommended Action Plan
| Priority | Action | Owner | How We Will Know |
| --- | --- | --- | --- |
| 1 | Review the ten slowest sellers in monthly account meetings and agree a response-time target | Account managers | Seller median below 24 h for two consecutive months |
| 2 | Share the BU scorecard monthly with BU heads | BU heads + CS lead | Fewer red ▲ in the M-2 to M-1 delta |
| 3 | Chase escalations over 7 days old weekly using the ticket-level table | CS team leads | Share of replies "Over 7 days" falls |
| 4 | Build a comprehensive Seller Health scorecard that combines all four pillars into one weighted score (see below) | Performance & Insights | Scorecard live for Tier 1 sellers, reviewed monthly |
| 5 | Automate the monthly run with Windows Task Scheduler | Performance & Insights | No missed monthly refresh |

#### Proposed Seller Health Scorecard
Each seller gets one score out of 100, built from the four Seller Health pillars. Every metric is first converted to a 0–100 score (for example, by percentile rank against other sellers in the same tier), averaged within its pillar, and then weighted:

```
Seller Health Score = 0.25 × Logistics & Fulfilment
                    + 0.25 × Customer Service & Responsiveness
                    + 0.25 × After Sales Customer Experience
                    + 0.25 × Compliance & Risk
```

| Pillar | Weight | Metrics | Status |
| --- | --- | --- | --- |
| Logistics & Fulfilment | 0.25 | Ship on time, seller cancellation rate, OOS rate, delivery time (days) | OOS rate live |
| Customer Service & Responsiveness | 0.25 | Response rate, response time (median FRT) | Live (this repository) |
| After Sales Customer Experience | 0.25 | Item return rate, item defective rate, item review score | Planned |
| Compliance & Risk | 0.25 | Listing violations, counterfeit cases | Planned |

- **Equal weights to start.** They can be tuned once the business agrees which pillar matters most, or set differently by Commercial Impact Tier (for example, weighting fulfilment more heavily for dropship sellers).
- **Bands for action.** Scores can be grouped into bands, such as Healthy, Watch and At Risk, that decide which sellers are raised in account reviews.
- **Minimum volumes apply.** A metric is scored only when the seller has enough orders or conversations in the period, as with the 5-reply rule for response time.

## My Contribution
I designed and built this project end to end, as the owner of marketplace performance reporting:
- **Data access:** set up the Zendesk OAuth client, moving access off a legacy API token before Zendesk retires it.
- **Pipeline:** the extraction, transformation, Excel report and publishing scripts, including automatic-reply detection, vendor matching and the responder logic.
- **Data model and dashboards:** the Power BI semantic model, DAX measures and all report pages, plus SharePoint refresh and sharing.
- **Definitions and documentation:** set the response-time rules (what counts as a reply, whose clock it is) and wrote the user guides for each page.
- **Framework:** the Seller Profiling Framework this work feeds into.

## Limitations
These limitations should be considered when interpreting the results:

| Limitation | Next Step |
| --- | --- |
| Calendar hours include nights, weekends and public holidays | Add a business-hours version of first response time |
| First reply only; resolution time is not measured | Add time to final reply and number of exchanges |
| Whoever replies first stops the clock, even if they were only copied | Option to count only replies from the main recipient |
| Pipeline runs on one laptop | Move to a scheduled cloud job or a Power BI dataflow |
| Small BUs and sellers have few replies a month, so medians swing | Show reply counts beside every median; use quarterly views |
| Names depend on what Zendesk records | Map responders to a staff directory |

## Lessons Learnt
- Decide whose clock it is before measuring. A thread with a seller, a BU and other teams in copy needs a clear rule for who the response time belongs to.
- Automatic replies are the biggest hidden source of error. Validate classification rules against real examples before trusting them.
- Keep publishing separate from processing. Monthly files in SharePoint made it possible to reprocess history without touching the Power BI model.
- In DAX, avoid variable names that clash with functions or reserved words (`FirstDate`, `Before`), and never sort a column by one calculated from it.

---
                                                       Thank you for reading!
