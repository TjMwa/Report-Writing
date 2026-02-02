# Project Roadmap: Omni-Analyst Reporting Engine

This project tracks the evolution of `RepWri.py` from a simple script into a high-performance, adaptive data analytics engine.

## 🚀 Active Roadmap

### Phase 1: Core Adaptation & Discovery (COMPLETE)
- [x] **Autonomous Data Discovery**: Separate Metrics (numbers) from Dimensions (categories) automatically.
- [x] **Smart Normalization**: Correct negative financial values and normalize inconsistent date formats.
- [x] **Dynamic Field Mapping**: Target primary metrics (Revenue/Salary) based on keywords.

### Phase 2: Advanced Analytics & Viz (COMPLETE)
- [x] **Correlation Discovery**: Automated regression analysis (Strength INDEXING).
- [x] **Temporal Trend Detection**: Identify growth percentages over time.
- [x] **High-Fidelity Visual Suite**: Dual-chart PDFs (Bar Distribution + Correlation Scatters).

### Phase 3: Premium Reporting Architecture (COMPLETE)
- [x] **Management-Grade Layout**: Title page, executive overview, and strategic insight sections.
- [x] **CLI & Automation**: Added command-line argument support for batch processing.
- [x] **Error Resiliency**: Robust exception handling for large datasets.

### Phase 4: Multi-Source Expansion (COMPLETE)
- [x] **JSON Support**: Native ingestion of nested data formats (via `json_normalize`).
- [x] **Database Connectivity**: Direct ingestion from SQLite databases (.db/.sqlite) with auto-table discovery.
- [ ] **Web Data Connectors**: Future support for simple API endpoints.

---

## 📜 Project Changelog (Tracking Since Inception)

### [v2.2] - 2026-02-02
- **Feature**: Added **JSON Ingestion** with nested structure flattening.
- **Feature**: Added **SQLite Support** (.db/.sqlite) with autonomous table discovery.
- **UI**: Expanded file explorer filters to include new supported formats.
- **Docs**: Updated roadmap and project history tracking in `PLAN.md`.

### [v2.1] - 2026-02-02
- **Feature**: Developed **Correlation Discovery** module (Strength indexing).
- **Feature**: Added **Temporal Trend Detection** (Month-over-Month growth).
- **UI**: Added `SCATTER_CHART` for regression visualization.
- **Support**: Added CLI argument handling for automation.

### [v2.0] - 2026-02-02 (Major Overhaul)
- **Engine**: Scrapped hardcoded logic for the **DataEngine** class.
- **Engine**: Implemented autonomous field discovery (separating Metrics/Dimensions).
- **Cleaning**: Added automatic "Anomaly Detection" for negative salaries.
- **Report**: Redesigned PDF using `fpdf` with management themes ('magma' palette).
- **Scalability**: Optimized for 1000+ rows using Pandas vectorization.

### [v1.1] - 2026-01-30
- **UI**: Added Windows File Explorer dialogs for file selection and saving.
- **Feature**: Basic Word (.docx) document extraction using `python-docx`.

### [v1.0] - 2026-01-28
- Initial release: Basic CSV-to-PDF table generator with hardcoded "Service/Cost" logic.

---

## 🎯 Project Success Criteria
- [x] Script processes "copious amounts of data" without memory failure.
- [x] Report looks professional and is "executive-ready".
- [x] Intelligence layer provides actual insights, not just raw tables.
