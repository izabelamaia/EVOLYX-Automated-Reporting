EVOLYX | Automated Reporting

Automated data extraction, operational analytics and Excel dashboard generation using SQL Server and Python.

Overview

EVOLYX Automated Reporting is a data automation project designed to extract, process and transform operational data into structured reports and executive dashboards.

The solution integrates SQL Server and Python to automate data extraction, KPI calculations, performance analysis and Excel report generation.

Architecture

SQL Server
    |
    v
Data Extraction (Python + Pandas)
    |
    v
Data Processing & KPI Calculation
    |
    v
Excel Report Generation
    |
    v
Executive Dashboard

Technologies

- Python
- Microsoft SQL Server
- SQL
- Pandas
- PyODBC
- OpenPyXL
- Excel

Project Structure

Automated_Reporting/
│
├── database/
│   └── scripts/
│       └── 01_create_schema.sql
│
├── reports/
│   └── Automated_Reporting.xlsx
│
├── src/
│   ├── connection.py
│   ├── extraction.py
│   └── export.py
│
├── .env.example
├── .gitignore
├── main.py
├── requirements.txt
└── README.md

Database

The SQL Server database includes operational tables and analytical views.

Analytical Views

- "vw_kpis_gerais"
- "vw_resumo_carteira"
- "vw_resumo_evolyx"
- "vw_resumo_ia"

Database Schema

The database structure is available in:

"database/scripts/01_create_schema.sql"

The project uses synthetic data for development and demonstration purposes. The data itself is not included in this repository.

Reports & Analytics

The automated report includes:

- Executive dashboard
- General operational indicators
- Portfolio analysis
- EVOLYX performance
- AI performance
- Operational error metrics
- Agreement analysis
- Performance comparison charts

Installation

1. Clone the repository

git clone YOUR_REPOSITORY_URL
cd Automated_Reporting

2. Create a virtual environment

python -m venv .venv

3. Activate the environment

Windows PowerShell:

.\.venv\Scripts\Activate.ps1

4. Install dependencies

pip install -r requirements.txt

5. Configure environment variables

Create a ".env" file based on ".env.example":

DB_SERVER=YOUR_SERVER
DB_DATABASE=YOUR_DATABASE
DB_DRIVER=ODBC Driver 18 for SQL Server

Configure the SQL Server connection according to your local environment.

6. Execute the automation

python main.py

The generated Excel report will be saved in the "reports/" directory.

Project Goals

- Automate repetitive reporting processes.
- Integrate SQL Server databases with Python.
- Transform operational data into actionable indicators.
- Improve data visibility and performance monitoring.
- Develop scalable data automation solutions.

---

EVOLYX | Data Automation & Operational Analytics