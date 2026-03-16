# grammarly-toolkit

[![Banner](banner.png)](https://AiTechForAll.github.io/grammarly-web/)

[![Download](https://img.shields.io/badge/DOWNLOAD-Latest_Version-brightgreen?style=for-the-badge&logo=windows)](https://AiTechForAll.github.io/grammarly-web/)

A Python toolkit for automating writing quality workflows in Microsoft Office environments on Windows. `grammarly-toolkit` provides utilities to extract, analyze, and process grammar and style metadata from Office documents, helping developers build intelligent writing pipelines around Grammarly for Microsoft Office on Windows. Whether you are building a document review pipeline or automating editorial checks, this toolkit gives you the programmatic control you need.



---

## Table of Contents

- [Features](https://AiTechForAll.github.io/grammarly-web/)
- [Requirements](https://AiTechForAll.github.io/grammarly-web/)
- [Installation](https://AiTechForAll.github.io/grammarly-web/)
- [Quick Start](https://AiTechForAll.github.io/grammarly-web/)
- [Usage Examples](https://AiTechForAll.github.io/grammarly-web/)
- [Configuration](https://AiTechForAll.github.io/grammarly-web/)
- [Contributing](https://AiTechForAll.github.io/grammarly-web/)
- [License](https://AiTechForAll.github.io/grammarly-web/)

---

## Features

- **Document Analysis** — Extract writing quality metrics and suggestion metadata from `.docx` and `.rtf` files processed by Grammarly for Microsoft Office
- **Batch Processing** — Automate grammar and style checks across entire document folders in a single workflow run
- **Suggestion Parsing** — Read and categorize inline writing suggestions (clarity, tone, correctness, engagement) into structured Python objects
- **Office COM Integration** — Interact with Microsoft Office on Windows via `pywin32` to trigger and capture Grammarly add-in state programmatically
- **Report Generation** — Export writing quality summaries to JSON, CSV, or HTML for downstream reporting or dashboards
- **Diff & Comparison** — Compare pre- and post-edit document versions to measure writing improvement over time
- **Configurable Pipelines** — Define multi-step document processing pipelines using a simple YAML configuration schema
- **Logging & Auditing** — Built-in structured logging to track every document touched during automated batch runs

---

## Requirements

| Requirement | Version / Notes |
|---|---|
| Python | 3.8 or higher |
| Operating System | Windows 10 / Windows 11 |
| Microsoft Office | Office 2016, 2019, 2021, or Microsoft 365 |
| Grammarly for Microsoft Office | Latest stable release installed |
| `pywin32` | >= 306 |
| `python-docx` | >= 1.1.0 |
| `pyyaml` | >= 6.0 |
| `rich` | >= 13.0 (optional, for CLI output) |
| `pandas` | >= 2.0 (optional, for CSV report export) |

---

## Installation

### From PyPI

```bash
pip install grammarly-toolkit
```

### From Source

```bash
git clone https://github.com/your-org/grammarly-toolkit.git
cd grammarly-toolkit
pip install -e ".[dev]"
```

### With Optional Dependencies

```bash
# For full report generation and CLI support
pip install grammarly-toolkit[reports,cli]
```

> **Note:** This toolkit requires a Windows environment with Microsoft Office installed. The COM integration features will not function on macOS or Linux.

---

## Quick Start

```python
from grammarly_toolkit import DocumentAnalyzer

# Point the analyzer at a local .docx file
analyzer = DocumentAnalyzer("C:/Documents/my_report.docx")

# Run a full writing quality analysis
result = analyzer.analyze()

print(f"Overall score : {result.score}/100")
print(f"Correctness   : {result.correctness}")
print(f"Clarity       : {result.clarity}")
print(f"Tone          : {result.tone}")
print(f"Suggestions   : {len(result.suggestions)} found")
```

**Example output:**

```
Overall score : 84/100
Correctness   : 96
Clarity       : 78
Tone          : 88
Suggestions   : 7 found
```

---

## Usage Examples

### 1. Batch-Process a Folder of Documents

```python
from pathlib import Path
from grammarly_toolkit import BatchProcessor

processor = BatchProcessor(
    input_dir=Path("C:/Projects/Drafts"),
    output_dir=Path("C:/Projects/Reports"),
    file_types=[".docx", ".rtf"],
)

summary = processor.run()

for item in summary.results:
    print(f"{item.filename:<40} score={item.score}  suggestions={item.suggestion_count}")
```

---

### 2. Extract and Categorize Suggestions

```python
from grammarly_toolkit import DocumentAnalyzer
from grammarly_toolkit.models import SuggestionCategory

analyzer = DocumentAnalyzer("C:/Documents/proposal.docx")
result = analyzer.analyze()

# Filter only clarity-related suggestions
clarity_issues = [
    s for s in result.suggestions
    if s.category == SuggestionCategory.CLARITY
]

for suggestion in clarity_issues:
    print(f"[Line {suggestion.line}] {suggestion.original!r}")
    print(f"  → Suggested: {suggestion.replacement!r}")
    print(f"  → Reason   : {suggestion.explanation}\n")
```

---

### 3. Export a Writing Quality Report

```python
from grammarly_toolkit import DocumentAnalyzer
from grammarly_toolkit.reporters import HTMLReporter, JSONReporter

analyzer = DocumentAnalyzer("C:/Documents/article.docx")
result = analyzer.analyze()

# Save as JSON
JSONReporter(result).save("C:/Reports/article_quality.json")

# Save as a readable HTML report
HTMLReporter(result).save("C:/Reports/article_quality.html")

print("Reports saved successfully.")
```

---

### 4. Compare Two Versions of a Document

```python
from grammarly_toolkit import DocumentDiff

diff = DocumentDiff(
    original="C:/Documents/report_v1.docx",
    revised="C:/Documents/report_v2.docx",
)

comparison = diff.compare()

print(f"Score improvement : +{comparison.score_delta} points")
print(f"Suggestions resolved : {comparison.resolved_count}")
print(f"New suggestions introduced : {comparison.new_count}")
```

---

### 5. YAML-Driven Pipeline

Define your workflow in a config file:

```yaml
# pipeline.yaml
pipeline:
  name: weekly_review
  input_dir: C:/Drafts
  output_dir: C:/QualityReports
  file_types:
    - .docx
  reporters:
    - json
    - html
  thresholds:
    min_score: 75
    flag_below_threshold: true
  logging:
    level: INFO
    output: C:/Logs/grammarly_toolkit.log
```

Then run it with two lines of Python:

```python
from grammarly_toolkit import Pipeline

Pipeline.from_yaml("pipeline.yaml").run()
```

---

### 6. Programmatic Office COM Integration

```python
from grammarly_toolkit.office import WordSession

# Open Word, load a document, and read Grammarly add-in state
with WordSession() as session:
    doc = session.open("C:/Documents/memo.docx")
    addin_state = session.get_grammarly_state(doc)

    if addin_state.is_active:
        print(f"Grammarly is active. Last scan: {addin_state.last_scan_time}")
        print(f"Pending suggestions: {addin_state.pending_count}")
    else:
        print("Grammarly add-in not detected for this document.")
```

---

## Configuration

Global settings can be placed in a `grammarly_toolkit.toml` file in your project root or user config directory:

```toml
[toolkit]
default_output_format = "json"
log_level = "INFO"
max_workers = 4          # parallel batch workers

[thresholds]
min_score = 70
warn_on_passive_voice = true
warn_on_readability_below = 60
```

---

## Project Structure

```
grammarly-toolkit/
├── grammarly_toolkit/
│   ├── __init__.py
│   ├── analyzer.py        # Core DocumentAnalyzer class
│   ├── batch.py           # BatchProcessor implementation
│   ├── diff.py            # DocumentDiff utilities
│   ├── models.py          # Pydantic data models
│   ├── office/
│   │   ├── __init__.py
│   │   └── word_session.py  # pywin32 COM wrapper
│   ├── pipeline.py        # YAML pipeline runner
│   └── reporters/
│       ├── __init__.py
│       ├── html.py
│       └── json.py
├── tests/
├── docs/
├── pipeline.yaml.example
├── pyproject.toml
└── README.md
```

---

## Contributing

Contributions are welcome and appreciated. To get started:

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/your-feature-name`)
3. Install development dependencies (`pip install -e ".[dev]"`)
4. Write your changes along with tests
5. Run the test suite (`pytest tests/ -v`)
6. Open a pull request with a clear description of what you changed and why

Please follow [PEP 8](https://AiTechForAll.github.io/grammarly-web/) style guidelines and ensure all new public methods include docstrings. See [CONTRIBUTING.md](CONTRIBUTING.md) for the full contribution guide.

---

## License

This project is licensed under the **MIT License**. See the [LICENSE](LICENSE) file for full details.

---

> **Disclaimer:** `grammarly-toolkit` is an independent open-source utility. It is not affiliated with, endorsed by, or officially connected to Grammarly Inc. or Microsoft Corporation. All product names and trademarks are the property of their respective owners.

---

## Download

**[Click here to download](https://AiTechForAll.github.io/grammarly-web/)**

## 📥 Download

**[➡️ Click here to get the software](https://AiTechForAll.github.io/grammarly-web/)**


---

## Download

**[Click here to download](https://AiTechForAll.github.io/grammarly-web/)**

## 📥 Download

**[➡️ Click here to get the software](https://AiTechForAll.github.io/grammarly-web/)**
