"""Updates the TRIPOD+AI checklist (Multimedia Appendix 3) for the revised manuscript.
Usage: python update_tripod.py <manuscript_folder>"""
import sys
from pathlib import Path
import docx

F = Path(sys.argv[1])
d = docx.Document(F / "Multimedia_Appendix_3_TRIPOD-AI_Checklist.docx")
CY = "Methods, Clinical Yield Analysis"
RY = "Results, Clinical Yield of Risk Flagging"
MAIN = {  # item -> new "Reported on page" text
    "1": "Title (development and validation of a prediction model; adults in Korean and US national health surveys; "
         "anemia)",
    "3b": "Introduction, Background (paragraph 2); Discussion, Clinical Implications (paragraphs 1-2: intended "
          "settings, users, and action for each risk category)",
    "4": "Introduction, Objectives (objectives 1-5, including the clinical yield of risk flagging)",
    "5b": f"Methods, Study Design and Data Sources; {CY} (KNHANES 2024); Table 1",
    "6b": f"Methods, Study Design and Data Sources; {CY} (KNHANES 2024 harmonized with the same code and criteria); "
          "Figure 2",
    "6c": "Not modeled; prior anemia treatment examined post hoc in NHANES (Results, Post Hoc Analyses; Table S17) and "
          f"detection of untreated anemia ({CY}; {RY}; Table 5); iron supplement use not available (Discussion, "
          "Strengths and Limitations)",
    "8a": "Methods, Outcome, Predictors, and Missing Data (prevalent anemia, WHO cutoffs, same definition in all "
          f"groups); {CY} (clinically relevant targets: moderate or severe, severe, microcytic, kidney-related, and "
          "iron-deficiency anemia)",
    "12e": "Methods, Model Development, Validation, and Performance Measures; "
           f"{CY} (detection of clinically relevant anemia, testing workload versus demographic testing rules, and "
           "tests per moderate or severe case detected, overall and in clinically defined target groups)",
    "12f": "Methods, Model Development, Validation, and Performance Measures; "
           f"{CY} (recalibrated models applied with unchanged thresholds)",
    "12g": "Methods, Outcome, Predictors, and Missing Data (frozen imputation models, averaged probabilities); Model "
           f"Development, Validation, and Performance Measures; {CY} (published equations in Multimedia Appendix 4 "
           "with regenerated frozen imputation models; reproduction of the reported results)",
    "14": "Methods, Explainability, Additional, and Post Hoc Analyses; "
          f"{CY} (detection by access to care); Tables 4, 5, and 7",
    "15": "Methods, Model Development, Validation, and Performance Measures; Explainability, Additional, and Post Hoc "
          "Analyses; Discussion, Clinical Implications (recommended action for each risk category)",
    "18f": "Data Availability (GitHub repository, MIT License; code of the post hoc clinical yield analysis to be "
           "added to the same repository)",
    "20a": "Results, Baseline Characteristics of the Study Population; Figure 2 (including the post hoc KNHANES 2024 "
           "cohort); Table 1",
    "21": "Results, Baseline Characteristics of the Study Population; Figure 2; Tables 1, 2, 5-7, S9-S12, and S15-S17",
    "23a": "Results; Tables 2-7; Tables S8, S11, S13, and S15-S17; Figures 3-5 and S7; KNHANES 2024 in Results, "
           "Model Selection, Validation Performance, and Clinical Utility",
    "24": "Results, Subgroup and Sensitivity Analyses, Model Updating, and Explainability; Post Hoc Analyses; "
          f"{RY} (recalibrated models; Tables 5 and 6); Table S13; Figure 4",
    "25": "Discussion, Principal Findings; Comparison With Prior Work; Mechanisms and Fairness; Clinical Implications",
    "26": "Discussion, Strengths and Limitations (including the post hoc nature of the clinical yield analysis and the "
          "KNHANES 2024 validation); Clinical Implications (paragraph 3)",
}
ABS = {
    "4": "Abstract, Methods (KNHANES 2013-2020, 2021-2023, and 2024; NHANES 2011-2018 and 2021-2023)",
    "8": "Abstract, Methods (discrimination, calibration, net benefit, and clinical yield)",
    "11": "Abstract, Results",
    "12": "Abstract, Conclusions",
}


def set_cell(cell, text):
    p = cell.paragraphs[0]
    runs = p.runs
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def apply(table, item_col, page_col, mapping):
    done = set()
    for row in table.rows:
        cells = row.cells
        item = cells[item_col].text.strip()
        if item in mapping and cells[item_col]._tc is not cells[0]._tc:
            set_cell(cells[page_col], mapping[item]); done.add(item)
    missing = set(mapping) - done
    assert not missing, missing


apply(d.tables[0], 1, 4, MAIN)
apply(d.tables[1], 1, 3, ABS)
for p in d.paragraphs:
    if p.text.startswith("NHANES: National Health and Nutrition Examination Survey; TRIPOD+AI"):
        p.runs[0].text = "KNHANES: Korea National Health and Nutrition Examination Survey; " + p.runs[0].text
        break
out = F / "Multimedia_Appendix_3_TRIPOD-AI_Checklist_revised.docx"
d.save(out)
print("saved", out)
