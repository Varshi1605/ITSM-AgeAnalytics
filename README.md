# ITSM AgeAnalytics

A single-file Streamlit application for ITSM ticket ageing analysis across five modules — Incidents, Service Requests, Problems, Changes, and Releases — with intelligent column detection, risk scoring, and Excel report generation.

## Features

- **Intelligent Field Detection** — Automatically resolves column names from ServiceNow exports, invented naming schemes, and reversed word-order patterns (e.g. `Date Opened` vs `Opened Date`) using a 2-pass algorithm with alias matching + heuristic fallback
- **5 ITSM Modules** — Incidents, Service Requests, Problems, Changes, Releases — all sharing a unified backend with module-specific thresholds
- **Risk Scoring (0–100)** — Six weighted factors: age (30), breach status (20), severity/critical (25), priority/high (15), stale threshold (10), severity/medium (5)
- **Attention Flagging** — Three-tier escalation ladder: Monitor → Action required → Escalate, driven by risk score
- **Age Range Banding** — 0-30, 31-60, 61-90, >90 days
- **8-Sheet Excel Workbook** — Executive Summary, Aged Incidents, Stale Tickets, Stale Ticket Summary, Ageing Summary, Insights Recommendations, Ageing Drilldown, Stale Drilldown
- **Excel Formatting** — Priority colour-coding (Critical=Red, High=Orange, Medium=Yellow, Low=Green), drill-down hyperlinks, Excel Table objects, alternating row shading
- **Zero Charts** — No charts or PivotTables in Excel output (clean data export)
- **OneDrive Export** — Auto-save reports to a configurable OneDrive directory
- **Streamlit Cloud Ready** — Works with local files, OneDrive paths, or ServiceNow REST API data sources
- **Dark Theme UI** — Navy gradient background, glass-morphism sidebar, responsive layout

## Quick Start

### Prerequisites

- Python 3.10+
- pip

### Installation

```bash
pip install -r requirements.txt
```

### Run

```bash
streamlit run app.py
```

Open [http://localhost:8501](http://localhost:8501) in your browser.

## Data Sources

The app supports three ways to load data:

1. **Upload Excel/CSV** — Drag-and-drop any file containing ITSM ticket data
2. **ServiceNow REST API** — Enter instance URL, table name, and credentials to pull data directly
3. **OneDrive Local Path** — Point to a local Excel file in your OneDrive folder

## Column Detection

The app automatically detects fields using a 2-pass approach:

| Field | Alias matches (examples) |
|-------|--------------------------|
| `id` | `Number`, `Ticket ID`, `Incident ID`, `Record Number`, `sys_id` |
| `created` | `Created Date`, `Opened`, `sys_created_on`, `Submit Date` |
| `updated` | `Last Updated`, `sys_updated_on`, `Modified Date` |
| `resolved` | `Closed Date`, `resolved_at`, `Resolution Date` |
| `status` | `Status`, `state`, `incident_state`, `Workflow Status` |
| `group` | `Assigned Group`, `assignment_group`, `Support Group`, `Team` |
| `priority` | `Priority`, `Severity`, `Urgency`, `P1P2P3` |
| `sla` | `SLM Status`, `SLA Status`, `SLA Compliance` |

**Pass 1**: Exact alias match (case/space/underscore/punctuation insensitive).
**Pass 2**: Heuristic scoring — uniqueness ratio, average length, alphanumeric ratio, date patterns.

## Risk Score Calculation

| Factor | Points | Condition |
|--------|--------|-----------|
| Age | 30 | Ticket age exceeds threshold |
| Breach | 20 | SLA status = Breached |
| Severity (Critical) | 25 | Priority = Critical/P1 |
| Severity (High) | 15 | Priority = High/P2 |
| Severity (Medium) | 5 | Priority = Medium/P3 |
| Stale | 10 | No update within stale threshold |

**Attention flag**:
- Score ≥ 50 → Escalate
- Score ≥ 20 → Action required
- Score < 20 → Monitor

## Configuration

### Streamlit Config

Edit `.streamlit/config.toml` to customise:

```toml
[global]
developmentMode = false

[server]
headless = true
port = 8501
address = "localhost"
```

### OneDrive Output

Default output directory is `C:\Users\<username>\OneDrive - AgedINC`. Change `DEFAULT_OUTPUT_DIR` in `app.py` to match your OneDrive path.

## Project Structure

```
.
├── app.py              # Main application (single-file, ~1,240 lines)
├── requirements.txt    # Python dependencies
├── .streamlit/
│   └── config.toml     # Streamlit configuration
└── README.md
```

## Testing

The app includes a smoke test that verifies:

- Field detection across multiple naming conventions
- Risk score bounds (0–100) and attention flag logic
- Excel workbook structure (correct sheet order, no charts, formatting)
- Ageing summary pivot correctness

## License

MIT
