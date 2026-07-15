# GMS math plot reproducer

This program reads the original Tennessee assessment files and recreates the final figures used in my GMS math analysis.

## Install
python -m pip install -r requirements.txt

## Run
Place the source files and `gms_math_plots.py` in the same folder, then run:

python gms_math_plots.py --data-dir . --output-dir plots

The program recognizes the filenames used in this project. Explicit paths can be supplied when filenames differ:

```bash
python gms_math_plots.py \
  --school-2021 path/to/school_2021.xlsx \
  --school-2022 path/to/school_2022.xlsx \
  --school-2023 path/to/school_2023.xlsx \
  --school-2024 path/to/school_2024.xlsx \
  --school-2025 path/to/school_2025.xlsx \
  --district-2025 path/to/district_2025.xlsx \
  --output-dir plots
```

On Windows PowerShell, put the command on one line or use backticks instead of backslashes.

## Outputs

1. `01_wcs_large_districts_2025.png`
2. `02_feeder_math_vs_algebra_2025.png`
3. `03_actual_vs_expected_algebra_2025.png`
4. `04_gms_relative_to_wcs_2021_2025.png`
5. `05_gms_peer_district_pass_rates_2025.png`

A CSV containing the values used in each figure is written beside every PNG.

## Calculation definitions

- **Algebra I+ numerator:** grade-8 EOC enrollment in Algebra I, Geometry, or Algebra II.
- **Grade-8 cohort:** grade-8 ELA enrollment, including alternate-assessment enrollment.
- **Feeder math:** valid-test-weighted percentage meeting or exceeding grade-5 math TCAP among the configured feeder elementary schools.
- **Regression Model:** ordinary least squares with the Algebra I+ rate as the outcome and grade-8 ELA, Science, and Social Studies met/exceeded rates as separate predictors.
- **Pass-rate figure:** Tennessee suppresses the exact school values above 95%, so the pass bar is fixed at 95%.