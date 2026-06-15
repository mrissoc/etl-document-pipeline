# ETL Pipeline — SharePoint Extract, Excel Transformation & FTP Load to Data Warehouse

A production ETL pipeline that **extracts** documents from SharePoint, **transforms** their Excel data (date/time normalization and formula-to-value conversion), and **loads** the processed files into a data warehouse via FTP — with **automatic retries**, **email notifications** through the Microsoft Graph API, and **execution logging**.

This is a generalized version of a pipeline I built in industry. Company-specific details (credentials, endpoints, recipients and internal names) have been removed; the architecture, logic and techniques are the original ones.

## Pipeline overview

### Extract
Connects to SharePoint through the **Office 365 REST API** and downloads a set of source documents (`.xlsx`) to a local working directory.

### Transform
This is where the messiness of real-world Excel data is handled:

* **Date normalization** — detects date-like columns and converts heterogeneous formats (`dd-mm-yyyy`, `dd/mm/yyyy`, `yyyy-mm-dd`, …) to a consistent representation, without discarding values it cannot parse.
* **Excel time-fraction handling** — converts Excel's day-fraction numbers into `HH:MM:SS`, covering negative and zero edge cases.
* **Paste-as-values emulation** — reads formula *results* (not the formulas) and rewrites clean, value-only sheets, converting dates to Excel serial numbers. This replicates a manual "Paste Special → Values" step, removing fragile formula dependencies before the data leaves the pipeline.

### Load
Moves the processed files to a staging folder and uploads them to the data warehouse over **FTP**.

## Operational design (what makes it production-grade)

* **Retry logic** — up to 3 attempts with a configurable delay between them, so transient failures (network, locked files) don't break the daily run.
* **Notifications** — sends a success or failure email (failures include the captured error) through the **Microsoft Graph API**, authenticated with the OAuth client-credentials flow.
* **Execution logging** — records the status and timestamp of each run in a SharePoint tracking list, for monitoring.

## Tech stack

* **Python**, **pandas**, **openpyxl** — data processing
* **ftplib** — FTP load
* **Office365-REST-Python-Client** — SharePoint extract and run logging
* **Microsoft Graph API** (`requests` + OAuth) — email notifications

## Repository structure

| File | Description |
|---|---|
| `FTP_Definitivo.py` | End-to-end pipeline: extract, transform, load, notify and log |

> Single-file pipeline. If you later split it into modules (extract / transform / load), update this table.

## Configuration

All credentials and paths are read from configuration and are intentionally blank in this public version. Running it requires: a SharePoint site URL and an Azure app (client id / secret), FTP host and credentials, and a Microsoft 365 app registration for the notifications. **Never commit real credentials.**

## A note on reproducibility

The pipeline integrates with specific systems (SharePoint document libraries, an FTP destination and a Microsoft 365 tenant), so it is shared here as a demonstration of the architecture and data-transformation techniques rather than a runnable demo.

## Author

**[Your full name]** — Industrial Civil Engineer · M.Sc. in Industrial Engineering Sciences
GitHub: [@mrissoc](https://github.com/mrissoc) · LinkedIn: *[your profile link]*
