# MAGA vs. European Digital Regulation: A Timeline

A research dataset and interactive widget documenting 43 events from September 2024 to February 2026 in which the Trump administration, allied figures, and aligned organizations worked to undermine EU digital regulation — particularly the Digital Services Act (DSA) and Digital Markets Act (DMA).

---

## Repository contents

| File | Description |
|------|-------------|
| `timeline.xlsx` | The primary dataset (43 entries, 13 columns) |
| `build_timeline.py` | Python script that regenerates `timeline.xlsx` from scratch |
| `requirements.txt` | Python dependencies for the build script |
| `timeline_widget.html` | Standalone interactive timeline widget |
| `README.md` | This file |

---

## Dataset columns

| Column | Description |
|--------|-------------|
| ID | Entry identifier (T001–T060 range; not all numbers are used) |
| Date | ISO 8601 date (YYYY-MM-DD) |
| Title | Short headline |
| Description | Full narrative description |
| Status | `confirmed` or `reported` |
| Topics | Comma-separated topic tags (Congress, State Dept, White House, Musk/X, DSA/DMA, Far Right, Big Tech, NGOs) |
| Actors | Key individuals and organizations involved |
| Source 1–3 Title | Display name for each source |
| Source 1–3 URL | URL for each source |

---

## 1. Build script

`build_timeline.py` regenerates `timeline.xlsx` from hardcoded data. It is fully self-contained — anyone who clones this repository can reproduce the spreadsheet without the original `.xlsx` file.

### Requirements

- Python 3.8 or later
- `openpyxl` library

### Setup

```bash
pip install -r requirements.txt
```

### Run

```bash
python build_timeline.py
```

This overwrites (or creates) `timeline.xlsx` in the current directory.

### What it produces

- A formatted Excel workbook with a styled header row, alternating row colours, frozen header pane, and auto-filter enabled on all columns.
- All 43 timeline entries in chronological order.
- URL columns styled as hyperlinks.

---

## 2. Interactive widget

`timeline_widget.html` is a self-contained HTML file with no external dependencies. It can be:

- **Opened directly** in any modern browser (`File > Open`)
- **Embedded in a web article** via an `<iframe>`:

```html
<iframe
  src="timeline_widget.html"
  width="100%"
  height="800"
  style="border:none;"
  title="MAGA vs. European Digital Regulation: A Timeline">
</iframe>
```

### Features

- All 43 entries rendered as a scrollable vertical timeline
- **Filter by topic**: Congress, State Dept, White House, Musk/X, DSA/DMA, Far Right, Big Tech, NGOs
- **Click any entry** to expand it and read the full description, key figures, and sources
- **Click any topic tag** on an entry card to filter the timeline to that topic
- Entries grouped by year with visual year markers
- `confirmed` / `reported` status badges
- Responsive layout (works on mobile)
- No JavaScript frameworks or external requests required

---

## 3. Reproducing everything from scratch

```bash
# 1. Clone the repository
git clone <repo-url>
cd maga-fy-europe-timeline

# 2. Install Python dependencies
pip install -r requirements.txt

# 3. Regenerate the spreadsheet
python build_timeline.py

# 4. Open the widget
#    macOS/Linux:
open timeline_widget.html
#    Windows:
start timeline_widget.html
```

---

## ID numbering notes

Entry IDs are in the range T001–T060, but not all numbers are used — some were reserved for entries that were removed or never added. The three entries that were originally hand-entered without IDs have been assigned:

- **T008** — Trump signs memorandum "to Prevent the Unfair Exploitation of American Innovation" (2025-02-21)
- **T014** — Three European NGOs receive letters from Jim Jordan (2025-06-01)
- **T015** — Trump announces additional tariffs on countries with digital regulations (2025-08-25)

---

## Topics glossary

| Tag | Covers |
|-----|--------|
| Congress | House Judiciary Committee, Jim Jordan subpoenas and hearings |
| State Dept | State Department cables, diplomatic pressure, Sarah Rogers, Marco Rubio |
| White House | Presidential actions, executive orders, NSS, USTR |
| Musk/X | Elon Musk's intervention in European politics and DSA enforcement |
| DSA/DMA | Digital Services Act, Digital Markets Act, UK Online Safety Act |
| Far Right | AfD, Heritage Foundation, PNfV, Reform UK, Center for Fundamental Rights, ADF International |
| Big Tech | Platform companies subject to subpoenas or FTC pressure |
| NGOs | Civil society organizations targeted by US government actions |
