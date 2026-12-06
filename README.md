# Anemia risk flagging: post hoc clinical yield analysis

Code for the post hoc analyses added in revision of *Development and Validation of a Machine Learning–Based
Prediction Model for Anemia Risk Flagging: Using Korean and US National Health Surveys*:

- additional temporal validation in KNHANES 2024
- clinical yield of risk flagging (detection of clinically relevant anemia; testing workload versus
  demographic testing rules)
- performance and yield in clinically defined target groups (Table 7)
- updated participant flow diagram (Figure 2)

The scripts build on the published model-development repository
(<https://github.com/dahyunn525-blip/anemia-risk-flagging>). Clone it into `<work>/repo`.
Predictions use the published model equations (Multimedia Appendix 4) with the frozen development imputation
models, which are regenerated from KNHANES 2013-2020 using the published code and random seeds.

## Data

No individual-level data are included. KNHANES data are available from the Korea Disease Control and
Prevention Agency after registration (<https://knhanes.kdca.go.kr>); the data use agreement does not permit
redistribution. Place the annual files (`hnYY_all.sas7bdat`, 2013-2024) in one folder. NHANES files
(2011-2018 and 2021-2023) are public (<https://wwwn.cdc.gov/nchs/nhanes/>); download them into `<work>/data/nhanes`.

## Order of scripts

`<work>` is a working folder holding `repo/` and `data/`; `<knhanes>` is the folder with the KNHANES files.

| Step | Script | Purpose |
|---|---|---|
| 1 | `prep_kn.py <work> <knhanes>` | Builds the harmonized KNHANES and NHANES analysis samples with the published preprocessing code |
| 2 | `build.py <work>` | Builds the NHANES cohort with ferritin, anemia treatment, and usual source of care |
| 3 | `regen.py <work> <n_jobs>` | Regenerates the frozen development imputation models (Tier A and Tier B) |
| 4 | `clin2.py <work> <knhanes> <out.xlsx>` | Scores the validation cohorts (KNHANES 2021-2023, KNHANES 2024, NHANES) and computes the clinical yield tables |
| 5 | `ci24.py <work>` | Bootstrap CIs for the KNHANES 2024 validation |
| 6 | `explore.py <work>`, `explore_ci.py <work>` | Exploratory subgroup yield |
| 7 | `target_groups.py <work> <in.xlsx> <out.xlsx>` | Target-group analysis (Table 7) |
| 8 | `fig2.py <work> <knhanes>` | Participant flow diagram including KNHANES 2024 |
| 9 | `revise_manuscript.py`, `update_tripod.py` | Write the results into the revised manuscript and TRIPOD+AI checklist |

`clinical_yield_results_v3_KNHANES_NHANES.xlsx` contains the aggregate results reported in the manuscript.

Software: Python 3.11.4, scikit-learn 1.9.0, pandas 3.0.3, statsmodels 0.14.6, pyreadstat, python-docx.

## License

MIT
