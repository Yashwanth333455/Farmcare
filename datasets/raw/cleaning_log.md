# Cleaning log

- Height_cm: 8 values <= 0 set to blank (rows kept)
- Pest_Severity: 155 rows had a severity but no pest -> severity set to 'None'
- Pest_Severity: 195 rows had a pest but severity 'None' -> severity blanked, Pest_Severity_Conflict=1
- Fertilizer: 205 rows where type and amount disagree (type 'No fertilizer' with amount > 0, or a type with amount 0) -> values kept, Fertilizer_Conflict=1
- Duplicates removed: 0
- Indoor file: 1000 rows in, 1000 rows out, 19 columns
- plants.csv: re-encoded from Windows-1252 to UTF-8; 4 exact duplicate rows removed; 596 rows in, 592 out
- plants.csv: Watering grouped into Weekly / Regular / When dry / Keep moist (13 phrases -> 4); original text kept in watering_original
- plants.csv: columns renamed to snake_case; Growth/Soil/Sunlight lowercased; Fertilization 'No' -> 'None'
