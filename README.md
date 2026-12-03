# studio-central-data-qa-pipeline
Automated Data &amp; Asset QA Pipeline using PostgreSQL, Excel Rule Sync, Jenkins, Docker, Streamlit &amp; MCP workflows.

Studio Central — Automated Data & Asset QA Pipeline

An end-to-end Data Operations, Rule-Synchronization, and Automated QA Pipeline designed to enforce strict validation rules, eliminate manual verification bottlenecks, and monitor batch throughput across multi-stage workflows.

Built using PostgreSQL, Python, Excel (Single Source of Truth), Jenkins, Docker, Streamlit, and AI/MCP-assisted workflows.

Architecture Overview
Key Capabilities

Excel-to-PostgreSQL Rule Synchronization (Single Source of Truth)

Non-technical stakeholders maintain validation thresholds, naming conventions, and format rules in a structured Excel workbook (Pipeline_Rules.xlsx).
Automated Python sync scripts push validated rule updates into PostgreSQL (pipeline_rules, retopo_rules), preventing config drift between ops and engineering.

Automated Quality Gates (Jenkins + Docker)

Containerized validation workers run deterministic checks against incoming batches (file formats, naming conventions, metadata completeness, and schema integrity).
Blocks non-compliant items in a dedicated staging/review queue before they reach downstream production folders.

Operational Visibility & Exception Tracking (Streamlit + SQL)

Live SQL-backed operational dashboards track pass/fail rates, daily throughput, and recurring validation exceptions.
Replaces manual spreadsheet cross-checking with repeatable, auditable database queries.

AI & MCP-Assisted Operations

Connected AI assistants via Model Context Protocol (MCP) to PostgreSQL, Google Sheets, Gmail, and local automation scripts to accelerate exception triage, reporting, and documentation.
Tech Stack
Layer	Tools
Database & Validation	PostgreSQL, SQL (Validation, Reconciliation, Anomaly Audits)
Source Rules & Reporting	Advanced Excel (XLOOKUP, VLOOKUP, Pivot Tables), Google Sheets (IMPORTRANGE), Looker Studio, Streamlit
Automation & CI/CD	Python (AI-assisted scripting), Jenkins, Docker
AI & Integration	Model Context Protocol (MCP), Claude / Gemini CLI & IDE Workflows
About the Author

Siddharth Sharma — Data Analyst & Data Operations Lead (3+ years corporate experience at Gmaven & Webscript India)

LinkedIn: siddharth-sharma-4813711a5
Contact: siddharthatri2612@gmail.com | +91 98171 15335
