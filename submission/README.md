# PRCE-001 Medical Data History

This submission contains:

- `Dockerfile`: MySQL 8 environment requested by the brief.
- `docker-compose.yml`: convenient local startup configuration.
- `medical_data_history_queries.sql`: solutions for all 35 tasks.
- `PRCE-001_Medical_Data_History_Report.docx`: formatted submission report.
- `validation_results.json`: results from 65 independent validation assertions.
- `scripts/validate_queries.py`: automated validation against the live database.
- `scripts/build_report.py`: generates the Word report from SQL and results.

## Prerequisites

- **Python 3.8+** for validation and report generation
- **Docker** (optional) for local MySQL environment

Install Python dependencies:

```powershell
pip install -r requirements.txt
```

## Start the SQL environment (Docker)

Set a local root password and start MySQL:

```powershell
$env:MYSQL_ROOT_PASSWORD = "choose-a-strong-local-password"
docker compose up --build -d
```

Open a MySQL shell:

```powershell
docker compose exec mysql mysql -uroot -p project_medical_data_history
```

On first startup, the SQL file auto-imports into the database via
`/docker-entrypoint-initdb.d/`. The supplied project database is remote,
so its credentials are intentionally not stored in the Docker files or repository.

## Re-run validation

The validation script reads the connection details from the supplied project
PDF without printing or storing them in source files:

```powershell
python scripts/validate_queries.py
```

The latest run passed all 35 tasks and all 65 assertions.

## Re-generate the Word report

```powershell
python scripts/build_report.py
```

## Notes

- Task 22 duplicates task 21 in the supplied PDF, so the same query is shown.
- Task 33 is interpreted using the standard obesity threshold:
  `BMI = weight_kg / height_m^2`, with `BMI >= 30`.
- Task 5 modifies data. Run it only when the database owner permits updates.
