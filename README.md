# pybroad

Python helper tools for AE Broadcast Simple Protocol (AESP).

This repository provides:

- `broadcast_client.py` — core AE Broadcast client wrapper for historical and quote data
- `pandas_example.py` — examples for working with returned data as pandas DataFrames
- `ibovespa_12m_chart.py` — generate a 12-month Ibovespa HTML chart from AE Broadcast data
- `requirements.txt` — dependencies for the project
- `.env.example` — environment variable template for local credentials

## Setup

1. Create a Python virtual environment:
   ```powershell
   python -m venv .venv
   ```
2. Activate it:
   ```powershell
   .\.venv\Scripts\Activate.ps1
   ```
3. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
4. Copy `.env.example` to `.env` and set your credentials:
   ```powershell
   copy .env.example .env
   ```

## Required Environment Variables

Set values in `.env`:

```text
AE_LOGIN=your.email@example.com
AE_SENHA=your_password_here
```

## Usage

- Run `test.py` to validate the BCH helper and pandas integration.
- Run `pandas_example.py` to see sample data analysis workflows.
- Run `ibovespa_12m_chart.py` to generate `ibovespa_12m.html`.

## GitHub Notes

- `.gitignore` already excludes local files such as `.env`, `.venv`, generated HTML, CSV exports, and Python cache files.
- Do not commit `.env` or any secret credentials.

## Notes

This project is designed to work with AE Broadcast software installed locally and expects the AE Broadcast DLLs to be available under the configured installation path.