# Youth mental health research toolkit

Two working tools built for a Research Assistant application at the Yeo Boon Khim Mind Science Centre, National University of Singapore.

**Live site:** https://shivam21jodha.github.io/youth-research-toolkit/

| Tool | What it does |
| --- | --- |
| [Research map](https://shivam21jodha.github.io/youth-research-toolkit/map.html) | All 111 papers on the centre's public publication list, coded by age group and method. Shows the centre's turn toward young people, the gap (0 of 16 young-people papers test a digital tool, 1 is a trial) and three research questions. Searchable table of every paper. |
| [Participant tracker](https://shivam21jodha.github.io/youth-research-toolkit/tracker.html) | A 6-month, two-arm youth study with 30 made-up participants. Works out each next visit (baseline, 3-month, 6-month), flags anyone overdue, past the visit window or out of contact for 30+ days, and shows the recruitment funnel and retention by arm. Editable in the browser; changes stay in that browser. |
| [tracker.xlsx](tracker.xlsx) | The same tracker as a spreadsheet: visit rules as formulas, dropdowns, flag colours and an overview sheet. |

## Data

- `data/publications.csv` / `.json`: 111 papers with year, title, link, the centre's own topic tags, and hand-coded age group and method.
- `data/year_study.json`: share of students in the clinical range by student and parent report, from the abstract of Wong et al. (2024), *Frontiers in Psychiatry*.
- `data/participants_sample.csv`: made-up sample participants. No real people.

## Build

Plain HTML, CSS and JavaScript with no frameworks; the pages work offline once loaded. A Python script puts the data into the pages and writes the spreadsheet:

```
pip install openpyxl
python scripts/build.py
```

## Method and limits

Age group and method were coded from each paper's title and summary, so a paper can be misread, and the public list may not include every paper by the centre's staff. Details are at the bottom of the map page.

Shivam Singh Jodha, December 2026 · [LinkedIn](https://www.linkedin.com/in/shivam21jodha)
