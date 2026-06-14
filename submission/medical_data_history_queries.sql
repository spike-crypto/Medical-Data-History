USE project_medical_data_history;

-- 1. Male patients
SELECT first_name, last_name, gender
FROM patients
WHERE gender = 'M';

-- 2. Patients without allergies
SELECT first_name, last_name
FROM patients
WHERE allergies IS NULL;

-- 3. Patient first names starting with C
SELECT first_name
FROM patients
WHERE first_name LIKE 'C%';

-- 4. Patients weighing between 100 and 120 kg, inclusive
SELECT first_name, last_name
FROM patients
WHERE weight BETWEEN 100 AND 120;

-- 5. Replace NULL allergies with NKA
UPDATE patients
SET allergies = 'NKA'
WHERE allergies IS NULL;

-- 6. Patient full names
SELECT CONCAT(first_name, ' ', last_name) AS full_name
FROM patients;

-- 7. Patients with full province names
SELECT p.first_name, p.last_name, pn.province_name
FROM patients AS p
JOIN province_names AS pn
  ON pn.province_id = p.province_id;

-- 8. Number of patients born in 2010
SELECT COUNT(*) AS patients_born_in_2010
FROM patients
WHERE YEAR(birth_date) = 2010;

-- 9. Tallest patient
SELECT first_name, last_name, height
FROM patients
WHERE height = (SELECT MAX(height) FROM patients);

-- 10. Selected patient IDs
SELECT *
FROM patients
WHERE patient_id IN (1, 45, 534, 879, 1000);

-- 11. Total admissions
SELECT COUNT(*) AS total_admissions
FROM admissions;

-- 12. Same-day admissions and discharges
SELECT *
FROM admissions
WHERE admission_date = discharge_date;

-- 13. Total admissions for patient 579
SELECT COUNT(*) AS total_admissions
FROM admissions
WHERE patient_id = 579;

-- 14. Unique Nova Scotia cities
SELECT DISTINCT city
FROM patients
WHERE province_id = 'NS'
ORDER BY city;

-- 15. Patients taller than 160 cm and heavier than 70 kg
SELECT first_name, last_name, birth_date
FROM patients
WHERE height > 160
  AND weight > 70;

-- 16. Unique birth years
SELECT DISTINCT YEAR(birth_date) AS birth_year
FROM patients
WHERE birth_date IS NOT NULL
ORDER BY birth_year;

-- 17. First names that occur only once
SELECT first_name
FROM patients
GROUP BY first_name
HAVING COUNT(*) = 1
ORDER BY first_name;

-- 18. First names starting and ending with S, at least six characters long
SELECT patient_id, first_name
FROM patients
WHERE first_name LIKE 'S%s'
  AND CHAR_LENGTH(first_name) >= 6;

-- 19. Patients diagnosed with Dementia
SELECT DISTINCT p.patient_id, p.first_name, p.last_name
FROM patients AS p
JOIN admissions AS a
  ON a.patient_id = p.patient_id
WHERE a.diagnosis = 'Dementia';

-- 20. First names ordered by name length, then alphabetically
SELECT first_name
FROM patients
ORDER BY CHAR_LENGTH(first_name), first_name;

-- 21. Male and female patient totals in one row
SELECT
  SUM(CASE WHEN gender = 'M' THEN 1 ELSE 0 END) AS male_patients,
  SUM(CASE WHEN gender = 'F' THEN 1 ELSE 0 END) AS female_patients
FROM patients;

-- 22. Duplicate of task 21 in the supplied brief
SELECT
  SUM(CASE WHEN gender = 'M' THEN 1 ELSE 0 END) AS male_patients,
  SUM(CASE WHEN gender = 'F' THEN 1 ELSE 0 END) AS female_patients
FROM patients;

-- 23. Repeated admissions for the same diagnosis
SELECT patient_id, diagnosis
FROM admissions
GROUP BY patient_id, diagnosis
HAVING COUNT(*) > 1;

-- 24. Patient totals by city
SELECT city, COUNT(*) AS patient_count
FROM patients
GROUP BY city
ORDER BY patient_count DESC, city ASC;

-- 25. Every patient and doctor with their role
SELECT first_name, last_name, 'Patient' AS role
FROM patients
UNION ALL
SELECT first_name, last_name, 'Doctor' AS role
FROM doctors;

-- 26. Allergies ordered by popularity
SELECT allergies, COUNT(*) AS patient_count
FROM patients
WHERE allergies IS NOT NULL
GROUP BY allergies
ORDER BY patient_count DESC, allergies;

-- 27. Patients born during the 1970s
SELECT first_name, last_name, birth_date
FROM patients
WHERE birth_date >= '1970-01-01'
  AND birth_date < '1980-01-01'
ORDER BY birth_date;

-- 28. Formatted patient names
SELECT CONCAT(UPPER(last_name), ',', LOWER(first_name)) AS full_name
FROM patients
ORDER BY first_name DESC;

-- 29. Provinces whose patients' combined height is at least 7,000 cm
SELECT province_id, SUM(height) AS total_height
FROM patients
GROUP BY province_id
HAVING SUM(height) >= 7000;

-- 30. Weight range for patients with last name Maroni
SELECT MAX(weight) - MIN(weight) AS weight_difference
FROM patients
WHERE last_name = 'Maroni';

-- 31. Admissions grouped by day of month
SELECT
  days.day_of_month,
  COUNT(admissions.admission_date) AS admission_count
FROM (
  SELECT 1 AS day_of_month UNION ALL SELECT 2 UNION ALL SELECT 3
  UNION ALL SELECT 4 UNION ALL SELECT 5 UNION ALL SELECT 6
  UNION ALL SELECT 7 UNION ALL SELECT 8 UNION ALL SELECT 9
  UNION ALL SELECT 10 UNION ALL SELECT 11 UNION ALL SELECT 12
  UNION ALL SELECT 13 UNION ALL SELECT 14 UNION ALL SELECT 15
  UNION ALL SELECT 16 UNION ALL SELECT 17 UNION ALL SELECT 18
  UNION ALL SELECT 19 UNION ALL SELECT 20 UNION ALL SELECT 21
  UNION ALL SELECT 22 UNION ALL SELECT 23 UNION ALL SELECT 24
  UNION ALL SELECT 25 UNION ALL SELECT 26 UNION ALL SELECT 27
  UNION ALL SELECT 28 UNION ALL SELECT 29 UNION ALL SELECT 30
  UNION ALL SELECT 31
) AS days
LEFT JOIN admissions
  ON DAY(admissions.admission_date) = days.day_of_month
GROUP BY days.day_of_month
ORDER BY admission_count DESC, day_of_month;

-- 32. Patients grouped into 10 kg weight bands
SELECT FLOOR(weight / 10) * 10 AS weight_group, COUNT(*) AS patient_count
FROM patients
WHERE weight IS NOT NULL
GROUP BY FLOOR(weight / 10) * 10
ORDER BY weight_group DESC;

-- 33. Obesity flag based on BMI >= 30
SELECT
  patient_id,
  weight,
  height,
  CASE
    WHEN weight / POWER(height / 100, 2) >= 30 THEN 1
    ELSE 0
  END AS isObese
FROM patients;

-- 34. Epilepsy patients attended by a doctor named Lisa
SELECT DISTINCT p.patient_id, p.first_name, p.last_name, d.specialty
FROM patients AS p
JOIN admissions AS a
  ON a.patient_id = p.patient_id
JOIN doctors AS d
  ON d.doctor_id = a.attending_doctor_id
WHERE a.diagnosis = 'Epilepsy'
  AND d.first_name = 'Lisa';

-- 35. Temporary passwords for patients with at least one admission
SELECT DISTINCT
  p.patient_id,
  CONCAT(
    p.patient_id,
    CHAR_LENGTH(p.last_name),
    YEAR(p.birth_date)
  ) AS temp_password
FROM patients AS p
JOIN admissions AS a
  ON a.patient_id = p.patient_id
ORDER BY p.patient_id;
