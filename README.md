# Vision Inspection Analytics

**Automated defect intelligence pipeline for industrial fabric inspection.**

Parses thousands of XML defect reports from ARGUS vision inspection systems, transforms raw machine data into structured Excel analytics, and serves an interactive quality dashboard — replacing hours of manual report review with instant, actionable insights.

---

## The Problem

Industrial vision inspection systems like ARGUS generate XML reports for every roll of fabric inspected — one file per roll, hundreds to thousands of files per week. On a typical production line, operators and quality engineers face:

- **Data buried in XML** — defect coordinates, severity scores, camera IDs, and timestamps locked in individual files with no cross-roll visibility
- **No trend detection** — whether defect rates are climbing, which shifts produce worse quality, or which fabric types are most problematic is invisible without aggregation
- **Manual Excel work** — engineers spend 2-3 hours per day copying data from reports into spreadsheets just to get basic summaries
- **Reactive quality management** — problems are found after the fact instead of during production

## The Solution

This pipeline automates the entire flow from raw inspection XML → structured Excel export → interactive analytics dashboard, and adds a quality intelligence layer that answers questions the raw data never could.

### What It Does

1. **Batch XML Parsing** — Scans a folder of ARGUS XML reports, extracts roll metadata (machine, operator, fabric, timestamps) and every individual defect record (type, position, dimensions, camera, severity)

2. **Multi-Sheet Excel Export** — Generates a formatted `.xlsx` workbook with:
   - **Rolls Summary** — one row per roll with all inspection metadata
   - **Defects Detail** — every individual defect across all rolls
   - **Downtime Analysis** — daily runtime vs. stoppage time with uptime percentages
   - **Vision Shutdowns** — gap detection between consecutive rolls, revealing when the inspection system was offline
   - **Statistics** — aggregate defect counts by type, machine, and fabric

3. **Quality Intelligence Layer** — Goes beyond data export to generate analytics:
   - **Defect Density Trends** — defects per 100m over time (improving or worsening?)
   - **Pareto Analysis** — which defect types drive 80% of quality issues
   - **Camera Hotspot Mapping** — which inspection zones flag the most defects
   - **Shift Pattern Detection** — defect rate variation across night/morning/afternoon shifts
   - **Fabric Quality Benchmarks** — per-fabric defect density comparison
   - **Severity Classification** — defects bucketed by area into minor/moderate/major
   - **Width-Zone Distribution** — cross-machine defect heatmap by position

4. **Interactive Dashboard** — Browser-based Chart.js dashboard served via a local HTTP server, visualizing all metrics with dark-themed responsive charts

### GUI Application

The Excel converter includes a modern desktop GUI (CustomTkinter) with:
- Folder browser for selecting XML directories
- Date-range filtering (analyze last N days)
- File preview with auto-detected dates
- Progress bar with real-time status
- One-click export to formatted Excel

## Impact

Deployed on a production line inspecting ~100+ rolls/day:
- **Eliminated ~2-3 hours/day** of manual data compilation
- **Reduced defect response time** by surfacing trends that previously took days to notice
- **Enabled shift-level quality comparisons** that were previously impossible
- **Identified camera zone hotspots** pointing to mechanical alignment issues

## Tech Stack

- **Python 3.8+** — core parsing and analytics engine
- **openpyxl** — formatted Excel workbook generation
- **CustomTkinter** — modern desktop GUI
- **Chart.js** — interactive browser dashboard
- **PyInstaller** — standalone `.exe` packaging (optional)

## Project Structure

```
vision-inspection-analytics/
├── src/
│   ├── xml_to_excel_converter.py   # Main GUI application
│   ├── parse_xml_data.py           # XML parser + analytics engine
│   ├── start_dashboard.py          # Local dashboard server
│   └── build_exe.py                # PyInstaller build script
├── dashboard/
│   └── dashboard.html              # Interactive analytics dashboard
├── sample_data/
│   └── sample_report.xml           # Anonymized sample XML
├── requirements.txt
└── README.md
```

## Quick Start

### Install Dependencies

```bash
pip install -r requirements.txt
```

### Run the GUI Converter

```bash
python src/xml_to_excel_converter.py
```
1. Click **Browse Folder** and select a directory containing ARGUS XML files
2. Adjust the date range or click **Select All Data**
3. Choose an output location
4. Click **Launch Analysis**

### Run the Dashboard

```bash
# First, generate the dashboard data
python src/parse_xml_data.py

# Then start the local server
python src/start_dashboard.py
```
Opens automatically at `http://localhost:8080`

### Build Standalone Executable (Optional)

```bash
python src/build_exe.py
```

## XML Format

The tool expects ARGUS-format XML inspection reports. See `sample_data/sample_report.xml` for the expected structure. Each file contains:

- `<Roll_Info>` — roll metadata (ID, machine, operator, fabric, timestamps, defect counts)
- `<Defects>` → `<Defect>` — individual defect records (camera, type, position, dimensions, area, score)

## Notes

- **Data Privacy**: All sample data in this repository is anonymized. No proprietary production data is included.
- **Scalability**: Tested with 3,000+ XML files in a single batch without issues.
- **Cross-Platform**: GUI runs on Windows (primary target), with CLI components working on any OS.

## Author

**Pradeep Buchadi**
Manufacturing Intelligence & Industry 4.0 Engineer

- GitHub: [@Pradeep-Buchadi](https://github.com/Pradeep-Buchadi)
- LinkedIn: [Pradeep Buchadi](https://linkedin.com/in/pradeep-buchadi)

## License

MIT License — see [LICENSE](LICENSE) for details.
