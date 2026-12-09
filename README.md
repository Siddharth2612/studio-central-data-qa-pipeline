# Studio Central — Automated Data & Asset QA Pipeline

[![Live Interactive Demo](https://img.shields.io/badge/🚀_Live_Interactive_Demo-Open_Dashboard-38bdf8?style=for-the-badge)](https://siddharth2612.github.io/studio-central-data-qa-pipeline/)
![PostgreSQL](https://img.shields.io/badge/PostgreSQL-316192?style=for-the-badge&logo=postgresql&logoColor=white)
![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Docker](https://img.shields.io/badge/Docker-2496ED?style=for-the-badge&logo=docker&logoColor=white)
![Jenkins](https://img.shields.io/badge/Jenkins-D24939?style=for-the-badge&logo=jenkins&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white)

An end-to-end **Data Operations, Rule-Synchronization, and Automated QA Pipeline** designed to enforce strict validation rules, eliminate manual verification bottlenecks, and monitor batch throughput across multi-stage workflows.

👉 **Try the Interactive Dashboard (Sample Sanitized Data):** **[https://siddharth2612.github.io/studio-central-data-qa-pipeline/](https://siddharth2612.github.io/studio-central-data-qa-pipeline/)**

---

## 📸 Live Dashboard Gallery

| Garment & Texturing Pipeline | Photogrammetry Pipeline |
| :---: | :---: |
| ![Garment Pipeline](assets/garment_pipeline.png) | ![Photogrammetry Pipeline](assets/photogrammetry_pipeline.png) |

| Character & Rigging Pipeline | Unreal Engine 5 Packaging Hub |
| :---: | :---: |
| ![Character Pipeline](assets/character_pipeline.png) | ![Unreal Packaging Hub](assets/unreal_packaging.png) |

---

## 🏗️ Architecture Overview

```mermaid
flowchart LR
    A["📊 Excel Rules Workbook<br/>(Single Source of Truth)"] --> B["🐍 Python Rule Sync<br/>(migrate_rules.py)"]
    B --> C[("🗄️ PostgreSQL<br/>(pipeline_rules & QA logs)")]
    C --> D["⚙️ Jenkins + 🐳 Docker<br/>(Automated QA Gates)"]
    D --> E["📈 Ops Dashboard<br/>(Throughput & Exception Tracking)"]
    F["🤖 AI / MCP Workflows<br/>(Automated Triage & Reporting)"] --> C
    F --> E
```

---

## ✨ Key Capabilities

- **📊 Excel-to-PostgreSQL Rule Synchronization (Single Source of Truth)**
  - Stakeholders maintain validation thresholds, naming conventions, and format rules in `Pipeline_Rules.xlsx`.
  - Automated Python sync scripts push validated rule updates into PostgreSQL (`pipeline_rules`, `retopo_rules`), preventing config drift.

- **🛡️ Automated Quality Gates (Jenkins + Docker)**
  - Containerized validation workers run deterministic checks against incoming batches (file formats, naming conventions, metadata completeness, and schema integrity).
  - Blocks non-compliant items in a dedicated review queue (`00_Pending_Review`) before they reach production folders.

- **🔄 Cross-Application Headless & CLI Pipeline Automation**
  - Automated repetitive multi-software handoffs across **Blender** (auto-open & geometry/LOD prep), **Cascadeur** (automated rigging), **Marvelous Designer** (automated cloth simulation & export), **Substance Painter** (auto-open, texture baking & export), and **Unreal Engine** (automated ingestion).
  - Enforces lossless PNG/EXR format standards and eliminates manual export/import human error.

- **📈 Operational Visibility & Exception Tracking (Streamlit + SQL)**
  - Live SQL-backed operational dashboards track pass/fail rates, daily throughput, and recurring validation exceptions.

- **🤖 AI & MCP-Assisted Operations**
  - Connected AI assistants via **Model Context Protocol (MCP)** to PostgreSQL, Google Sheets, Gmail, and local automation scripts to accelerate exception triage, reporting, and documentation.

- **⏰ Automated Recurring Operations SLA & Escalation Engine (`Google Sheets + Apps Script`)**
  - Added a dedicated [`ops_sla_automation/`](ops_sla_automation/ARCHITECTURE.md) system implementing single-point employee tracking, formula-driven cycle rollovers (`Next_Due_Date` with Sunday-skip), `LockService` + lifetime Cycle Idempotency Keys, audit-safe mistake rollback (`REVERTED` snapshots), a 5-minute Email Quota Telemetry monitor, Dual Pivot Tables, 4 executive KPI charts, and **direct Gmail 1-click `doGet` write-back** digests ([`Ops_SLA_Automation.gs`](ops_sla_automation/Ops_SLA_Automation.gs)).

---

## 🛠️ Tech Stack

| Layer | Tools |
| :--- | :--- |
| **Database & Validation** | PostgreSQL, SQL (Validation, Reconciliation, Anomaly Audits) |
| **Source Rules & Reporting** | Advanced Excel (`XLOOKUP`, `VLOOKUP`, Pivot Tables), Google Sheets (`IMPORTRANGE`, Pivot Tables), Looker Studio, Power BI, Streamlit |
| **Automation & CI/CD** | Python (AI-assisted scripting), Google Apps Script (`doGet`/`doPost` Webhooks), Jenkins, Docker |
| **AI & Integration** | Model Context Protocol (MCP), Claude / Gemini CLI & IDE Workflows |

---

## 👤 Author

**Siddharth Sharma** — Data Analyst & Data Operations Lead *(3+ years corporate experience at Gmaven & Webscript India)*
- 🔗 **LinkedIn:** [siddharth-sharma-4813711a5](https://www.linkedin.com/in/siddharth-sharma-4813711a5/)
- 📧 **Email:** `siddharthatri2612@gmail.com`
