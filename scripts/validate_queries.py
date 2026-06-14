import json
import re
from datetime import date
from decimal import Decimal
from pathlib import Path

import pymysql
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
PDF_PATH = ROOT / "PRCE-001_Medical Data History.pdf"
SQL_PATH = ROOT / "medical_data_history_queries.sql"
RESULT_PATH = ROOT / "validation_results.json"


def load_credentials():
    text = "\n".join((page.extract_text() or "") for page in PdfReader(PDF_PATH).pages)

    def between(start, end):
        match = re.search(
            re.escape(start) + r":\s*(.*?)\s*" + re.escape(end) + r":",
            text,
            re.S,
        )
        if not match:
            raise RuntimeError(f"Could not find {start} in the project brief.")
        return match.group(1).strip()

    password = re.search(r"Password:\s*(.*?)\s*SQLSchema:", text, re.S)
    if not password:
        raise RuntimeError("Could not find the database password in the project brief.")

    return {
        "host": between("Host", "DomainName"),
        "database": between("DBName", "Host"),
        "user": between("Username", "Password"),
        "password": password.group(1).strip(),
    }


def load_queries():
    sql = SQL_PATH.read_text(encoding="utf-8")
    blocks = re.split(r"(?=-- \d+\.)", sql)[1:]
    queries = {}
    for block in blocks:
        task = int(re.match(r"-- (\d+)\.", block).group(1))
        statement = "\n".join(
            line for line in block.splitlines() if not line.lstrip().startswith("--")
        ).strip().rstrip(";")
        queries[task] = statement
    if sorted(queries) != list(range(1, 36)):
        raise AssertionError("The SQL file must contain tasks 1 through 35.")
    return queries


def serializable(value):
    if isinstance(value, (date, Decimal)):
        return str(value)
    return value


def ordered_non_decreasing(values):
    return all(left <= right for left, right in zip(values, values[1:]))


def ordered_non_increasing(values):
    return all(left >= right for left, right in zip(values, values[1:]))


def validate():
    queries = load_queries()
    connection = pymysql.connect(
        **load_credentials(),
        connect_timeout=15,
        read_timeout=60,
        write_timeout=60,
        autocommit=False,
        cursorclass=pymysql.cursors.DictCursor,
    )
    results = {}

    def record(task, rows, assertions):
        failures = [message for passed, message in assertions if not passed]
        results[str(task)] = {
            "status": "PASS" if not failures else "FAIL",
            "row_count": len(rows),
            "columns": list(rows[0]) if rows else [],
            "sample": [
                {key: serializable(value) for key, value in row.items()}
                for row in rows[:3]
            ],
            "checks": len(assertions),
            "failures": failures,
        }

    try:
        with connection.cursor() as cursor:
            cursor.execute("SELECT COUNT(*) AS n FROM patients")
            patient_count = cursor.fetchone()["n"]
            cursor.execute("SELECT COUNT(*) AS n FROM admissions")
            admission_count = cursor.fetchone()["n"]

            all_rows = {}
            for task in range(1, 36):
                if task == 5:
                    continue
                cursor.execute(queries[task])
                all_rows[task] = cursor.fetchall()

            rows = all_rows[1]
            record(1, rows, [(all(r["gender"] == "M" for r in rows), "Every row must be male.")])

            rows = all_rows[2]
            cursor.execute("SELECT COUNT(*) AS n FROM patients WHERE allergies IS NULL")
            null_allergies = cursor.fetchone()["n"]
            record(
                2,
                rows,
                [
                    (len(rows) == null_allergies, "Row count must match NULL allergies."),
                    (null_allergies == 2059, "Current database should contain 2,059 NULL allergies."),
                ],
            )

            rows = all_rows[3]
            record(3, rows, [(all(r["first_name"].lower().startswith("c") for r in rows), "Every name must start with C.")])

            rows = all_rows[4]
            record(4, rows, [(len(rows) == 952, "Expected 952 patients in the inclusive range.")])

            cursor.execute("SELECT COUNT(*) AS n FROM patients WHERE allergies IS NULL")
            targets = cursor.fetchone()["n"]
            cursor.execute("SELECT COUNT(*) AS n FROM patients WHERE allergies = 'NKA'")
            existing_nka = cursor.fetchone()["n"]
            update_shape_ok = bool(
                re.search(
                    r"UPDATE\s+patients\s+SET\s+allergies\s*=\s*'NKA'\s+WHERE\s+allergies\s+IS\s+NULL",
                    queries[5],
                    re.I | re.S,
                )
            )
            rows = [{"rows_that_would_change": targets, "existing_nka_rows": existing_nka}]
            record(
                5,
                rows,
                [
                    (targets == 2059, "The update should target 2,059 current rows."),
                    (update_shape_ok, "The UPDATE must only replace NULL allergies with NKA."),
                ],
            )

            rows = all_rows[6]
            record(6, rows, [(len(rows) == patient_count, "There must be one full name per patient."), (all(" " in r["full_name"] for r in rows), "Every full name must contain a separator.")])

            rows = all_rows[7]
            record(7, rows, [(len(rows) == patient_count, "The province join must retain every patient."), (all(r["province_name"] for r in rows), "Every row must have a province name.")])

            rows = all_rows[8]
            cursor.execute("SELECT COUNT(*) AS n FROM patients WHERE birth_date >= '2010-01-01' AND birth_date < '2011-01-01'")
            expected = cursor.fetchone()["n"]
            record(8, rows, [(rows[0]["patients_born_in_2010"] == expected, "YEAR result must match the date-range count.")])

            rows = all_rows[9]
            cursor.execute("SELECT MAX(height) AS h FROM patients")
            max_height = cursor.fetchone()["h"]
            record(9, rows, [(len(rows) == 1, "The live data has one tallest patient."), (rows[0]["height"] == max_height, "Returned height must equal MAX(height).")])

            rows = all_rows[10]
            record(10, rows, [(set(r["patient_id"] for r in rows) == {1, 45, 534, 879, 1000}, "Returned IDs must exactly match the requested set.")])

            rows = all_rows[11]
            record(11, rows, [(rows[0]["total_admissions"] == admission_count == 5067, "Total admissions must be 5,067.")])

            rows = all_rows[12]
            record(12, rows, [(all(r["admission_date"] == r["discharge_date"] for r in rows), "Admission and discharge dates must match."), (len(rows) == 481, "Expected 481 same-day admissions.")])

            rows = all_rows[13]
            cursor.execute("SELECT COUNT(*) AS n FROM admissions WHERE patient_id = 579")
            expected = cursor.fetchone()["n"]
            record(13, rows, [(rows[0]["total_admissions"] == expected, "Count must match raw admissions for patient 579.")])

            rows = all_rows[14]
            cities = [r["city"] for r in rows]
            record(14, rows, [(cities == sorted(set(cities)), "Cities must be unique and alphabetically ordered."), (cities == ["Halifax", "Inverness", "Port Hawkesbury"], "Expected the three current NS cities.")])

            rows = all_rows[15]
            cursor.execute("SELECT COUNT(*) AS n FROM patients WHERE height > 160 AND weight > 70")
            expected = cursor.fetchone()["n"]
            record(15, rows, [(len(rows) == expected == 2091, "Expected 2,091 qualifying patients.")])

            rows = all_rows[16]
            years = [r["birth_year"] for r in rows]
            record(16, rows, [(years == sorted(set(years)), "Birth years must be unique and ascending.")])

            rows = all_rows[17]
            names = [r["first_name"] for r in rows]
            cursor.execute("SELECT COUNT(*) AS n FROM (SELECT first_name FROM patients GROUP BY first_name HAVING COUNT(*)=1) x")
            expected = cursor.fetchone()["n"]
            record(17, rows, [(len(rows) == expected == 319, "Expected 319 names occurring once."), (len(names) == len(set(names)), "Names must be unique.")])

            rows = all_rows[18]
            record(18, rows, [(all(r["first_name"].lower().startswith("s") and r["first_name"].lower().endswith("s") and len(r["first_name"]) >= 6 for r in rows), "Every name must satisfy the start/end/length rules."), (len(rows) == 11, "Expected 11 matching patients.")])

            rows = all_rows[19]
            ids = [r["patient_id"] for r in rows]
            cursor.execute("SELECT COUNT(DISTINCT patient_id) AS n FROM admissions WHERE diagnosis='Dementia'")
            expected = cursor.fetchone()["n"]
            record(19, rows, [(len(rows) == expected == 26, "Expected 26 distinct Dementia patients."), (len(ids) == len(set(ids)), "No patient should be duplicated in current data.")])

            rows = all_rows[20]
            names = [r["first_name"] for r in rows]
            record(20, rows, [(names == sorted(names, key=lambda value: (len(value), value.lower())), "Names must be sorted by length and then alphabetically.")])

            rows21 = all_rows[21]
            record(21, rows21, [(rows21[0]["male_patients"] == 2468, "Male total must be 2,468."), (rows21[0]["female_patients"] == 2062, "Female total must be 2,062."), (rows21[0]["male_patients"] + rows21[0]["female_patients"] == patient_count, "Gender totals must equal all patients.")])

            rows = all_rows[22]
            record(22, rows, [(rows == rows21, "Duplicate task 22 must match task 21 exactly.")])

            rows = all_rows[23]
            valid = True
            for row in rows:
                cursor.execute("SELECT COUNT(*) AS n FROM admissions WHERE patient_id=%s AND diagnosis=%s", (row["patient_id"], row["diagnosis"]))
                valid = valid and cursor.fetchone()["n"] > 1
            record(23, rows, [(valid, "Every returned patient/diagnosis pair must occur more than once."), (len(rows) == 11, "Expected 11 repeated patient/diagnosis pairs.")])

            rows = all_rows[24]
            counts = [r["patient_count"] for r in rows]
            record(24, rows, [(sum(counts) == patient_count, "City counts must total all patients."), (ordered_non_increasing(counts), "Patient counts must be descending.")])

            rows = all_rows[25]
            roles = [r["role"] for r in rows]
            record(25, rows, [(len(rows) == patient_count + 27, "Combined rows must equal patients plus doctors."), (set(roles) == {"Patient", "Doctor"}, "Only Patient and Doctor roles are allowed."), (roles.count("Patient") == patient_count and roles.count("Doctor") == 27, "Role totals must match source tables.")])

            rows = all_rows[26]
            counts = [r["patient_count"] for r in rows]
            record(26, rows, [(all(r["allergies"] is not None for r in rows), "NULL allergies must be excluded."), (ordered_non_increasing(counts), "Popularity counts must be descending."), (sum(counts) == patient_count - null_allergies, "All non-NULL allergy rows must be counted.")])

            rows = all_rows[27]
            dates = [r["birth_date"] for r in rows]
            record(27, rows, [(all(date(1970, 1, 1) <= value < date(1980, 1, 1) for value in dates), "Every birth date must be in the 1970s."), (ordered_non_decreasing(dates), "Birth dates must be ascending."), (len(rows) == 623, "Expected 623 patients born in the 1970s.")])

            rows = all_rows[28]
            record(28, rows, [(len(rows) == patient_count, "There must be one formatted name per patient."), (all("," in r["full_name"] for r in rows), "Every formatted name must contain a comma.")])

            rows = all_rows[29]
            record(29, rows, [(all(r["total_height"] >= 7000 for r in rows), "Every returned province must meet the threshold."), (len(rows) == 3, "Expected three provinces meeting the threshold.")])

            rows = all_rows[30]
            cursor.execute("SELECT MAX(weight)-MIN(weight) AS d FROM patients WHERE last_name='Maroni'")
            expected = cursor.fetchone()["d"]
            record(30, rows, [(rows[0]["weight_difference"] == expected, "Difference must match independent MAX-MIN calculation.")])

            rows = all_rows[31]
            counts = [r["admission_count"] for r in rows]
            record(31, rows, [(len(rows) == 31, "All 31 days of month must be present in the live data."), (sum(counts) == admission_count, "Daily counts must total all admissions."), (ordered_non_increasing(counts), "Admission counts must be descending.")])

            rows = all_rows[32]
            groups = [r["weight_group"] for r in rows]
            record(32, rows, [(sum(r["patient_count"] for r in rows) == patient_count, "Weight groups must total all patients."), (ordered_non_increasing(groups), "Weight groups must be descending."), (all(group % 10 == 0 for group in groups), "Every group label must be a multiple of 10.")])

            rows = all_rows[33]
            record(33, rows, [(len(rows) == patient_count, "There must be one BMI flag per patient."), (all(r["isObese"] in (0, 1) for r in rows), "isObese must be 0 or 1."), (all(r["isObese"] == (1 if r["weight"] / ((r["height"] / Decimal(100)) ** 2) >= 30 else 0) for r in rows), "Every flag must match an independent BMI calculation.")])

            rows = all_rows[34]
            ids = [r["patient_id"] for r in rows]
            cursor.execute("SELECT COUNT(DISTINCT a.patient_id) AS n FROM admissions a JOIN doctors d ON d.doctor_id=a.attending_doctor_id WHERE a.diagnosis='Epilepsy' AND d.first_name='Lisa'")
            expected = cursor.fetchone()["n"]
            record(34, rows, [(len(rows) == expected == 2, "Expected two matching patients."), (len(ids) == len(set(ids)), "No patient should be duplicated in current data.")])

            rows = all_rows[35]
            cursor.execute("SELECT COUNT(DISTINCT patient_id) AS n FROM admissions")
            admitted_patients = cursor.fetchone()["n"]
            cursor.execute(
                "SELECT patient_id, last_name, YEAR(birth_date) AS y FROM patients"
            )
            patient_sources = {
                row["patient_id"]: row for row in cursor.fetchall()
            }
            valid_passwords = all(
                row["temp_password"]
                == (
                    f'{row["patient_id"]}'
                    f'{len(patient_sources[row["patient_id"]]["last_name"])}'
                    f'{patient_sources[row["patient_id"]]["y"]}'
                )
                for row in rows
            )
            record(35, rows, [(len(rows) == admitted_patients == 3382, "Expected 3,382 patients with admissions."), (valid_passwords, "Every temporary password must match the required format.")])
    finally:
        connection.rollback()
        connection.close()

    failed = [task for task, result in results.items() if result["status"] != "PASS"]
    payload = {
        "database_snapshot": {
            "patients": patient_count,
            "admissions": admission_count,
            "validation_date": date.today().isoformat(),
        },
        "summary": {
            "tasks_checked": len(results),
            "tasks_passed": len(results) - len(failed),
            "tasks_failed": len(failed),
            "failed_tasks": failed,
            "total_assertions": sum(result["checks"] for result in results.values()),
        },
        "tasks": results,
    }
    RESULT_PATH.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    print(json.dumps(payload["summary"], indent=2))
    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    validate()
