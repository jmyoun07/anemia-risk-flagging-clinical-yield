"""Builds MN_FINAL_Anemia_revised.docx from MN_FINAL_Anemia.docx.

Usage: python revise_manuscript.py <manuscript_folder> <clinical_results.xlsx>
"""
import copy
from decimal import Decimal, ROUND_HALF_UP
import re
import sys
from pathlib import Path

import docx
import pandas as pd
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

FOLDER = Path(sys.argv[1])
RES = sys.argv[2]
d = docx.Document(FOLDER / "MN_FINAL_Anemia.docx")
body = d.element.body


# ----------------------------------------------------------------- helpers
def find(prefix):
    hits = [p for p in d.paragraphs if p.text.startswith(prefix)]
    if len(hits) != 1:
        raise ValueError(f"{len(hits)} paragraphs start with {prefix!r}")
    return hits[0]


SUB = re.compile(r"(HbA1c|m²|I²)")


def add_text(p, text, bold=None):
    """Adds text; 'HbA1c' gets a subscript '1c' as in the original."""
    for part in re.split(r"(HbA1c)", text):
        if not part:
            continue
        if part == "HbA1c":
            r = p.add_run("HbA"); r.bold = bold
            r = p.add_run("1c"); r.bold = bold; r.font.subscript = True
        else:
            r = p.add_run(part); r.bold = bold


def set_text(p, text, label=None):
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    for h in p._p.findall(qn("w:hyperlink")):
        p._p.remove(h)
    if label:
        add_text(p, label, bold=True)
        text = " " + text
    add_text(p, text)
    return p


def insert_after(anchor_el, template_p, text="", label=None, style=None):
    new = copy.deepcopy(template_p._p)
    for child in list(new):
        if child.tag != qn("w:pPr"):
            new.remove(child)
    anchor_el.addnext(new)
    p = Paragraph(new, template_p._parent)
    if style:
        p.style = d.styles[style]
    if text or label:
        set_text(p, text, label)
    return p


def delete(p):
    p._p.getparent().remove(p._p)


# ----------------------------------------------------------------- title, abstract
set_text(find("Cross-National Transportability"),
         "Development and Validation of a Machine Learning–Based Prediction Model for Anemia Risk Flagging: "
         "Using Korean and US National Health Surveys")
for r in d.paragraphs[0].runs:
    r.bold = True

set_text(find("Background: Anemia is common"),
         "Anemia in adults is common, often unrecognized, and can signal treatable conditions such as iron deficiency "
         "and chronic kidney disease. Routine complete blood count (CBC) testing is not recommended for asymptomatic "
         "adults, yet examination and routine chemistry data are often collected without a CBC.", "Background:")
set_text(find("Objective: The study aimed"),
         "The study aimed to develop and validate a machine learning (ML)–based model flagging adults for targeted "
         "hemoglobin testing from routine non-CBC data and to quantify its clinical yield.",
         "Objective:")
set_text(find("Methods: The Korea National Health"),
         "The Korea National Health and Nutrition Examination Survey (KNHANES) 2013-2020 was used for development, "
         "KNHANES 2021-2023 (and, post hoc, 2024) for temporal validation, and the US National Health and Nutrition "
         "Examination Survey (NHANES) 2011-2018 and 2021-2023 for external validation. Anemia was defined by World "
         "Health Organization cutoffs. Tier A used 20 nonlaboratory predictors; Tier B added 9 routine fasting "
         "biochemistry tests. Spline logistic regression and 5 ML algorithms were compared by 5×5 nested "
         "cross-validation with a prespecified parsimony rule. Frozen and recalibrated models were assessed for "
         "discrimination, calibration, and net benefit and, post hoc, for detection of clinically relevant anemia "
         "and testing workload versus demographic testing rules.", "Methods:")
set_text(find("Results: Tier A included"),
         "Development, temporal, and external cohorts included 44,947, 16,313, and 26,011 adults (Tier A) and "
         "43,652, 15,849, and 12,037 adults (Tier B). Spline logistic regression was selected; tuned gradient "
         "boosting gained ≤0.011 area under the receiver operating characteristic curve (AUROC). Tier B reached "
         "AUROCs of 0.800 (95% CI 0.790-0.810) in temporal and 0.795 (95% CI 0.781-0.808) in external validation "
         "(Tier A, 0.765 and 0.733) and 0.800 in KNHANES 2024. External calibration slopes (0.66-0.72) were corrected "
         "by recalibration. Tier B flagged 87.4% (Korea) and 85.7% (United States) of moderate or severe anemia (94.9% "
         "and 97.6% in adults with diabetes) and "
         "97.9% and 95.8% of anemia with reduced kidney function; its high-risk category (12.5%-12.9% of adults) "
         "contained about 60% of moderate or severe cases. Compared with testing women aged 20-49 years and adults "
         "aged ≥65 years, Tier B required 171 (95% CI 164-180) and 189 (95% CI 179-198) fewer tests per 1000 adults "
         "in Korea and the United States without missing more moderate or severe anemia. After US recalibration, "
         "Tier B flagged 93.2% of moderate or severe anemia and 96.5% of iron-deficiency anemia in women aged 20-49 "
         "years while testing 41.4% of adults. Performance was lower in premenopausal women, and underprediction "
         "persisted in non-Hispanic Black adults.", "Results:")
set_text(find("Conclusions: Models from Korean"),
         "An ML development framework yielded a transparent logistic regression model flagging Korean and US adults "
         "at increased risk of anemia. With routine chemistry, the model captured most "
         "clinically actionable anemia while requiring about one-third fewer hemoglobin tests than a demographic "
         "testing rule in both countries, supporting its use to prompt targeted CBC testing when chemistry is drawn "
         "without a CBC. Prospective evaluation is needed before routine use.", "Conclusions:")
set_text(find("Keywords:"),
         "anemia; hemoglobin; iron deficiency; prediction model; machine learning; external validation; risk "
         "stratification; clinical decision support; Korea National Health and Nutrition Examination Survey; "
         "National Health and Nutrition Examination Survey", "Keywords:")

# ----------------------------------------------------------------- introduction
set_text(find("Routine CBC testing of all adults"),
         "Whether a hemoglobin test is obtained depends on the setting. In the United States, the US Preventive "
         "Services Task Force addresses anemia screening only in pregnancy [61], and lipid profiles, glycated "
         "hemoglobin (HbA1c), liver enzymes, and creatinine are frequently measured in primary care and chronic "
         "disease follow-up without a CBC. In Korea, the national general health screening program includes "
         "hemoglobin [62], so a nonlaboratory model is mainly relevant outside that program, for example in "
         "community, occupational, pharmacy, or telehealth settings without blood testing. A model using "
         "questionnaire items, a basic physical examination, and, optionally, chemistry results that are already "
         "available could flag people whose pretest probability of anemia justifies a targeted hemoglobin test. Such "
         "flagging supports, but does not replace, diagnostic testing; calibration, the number of tests required, and "
         "the types of anemia detected or missed therefore matter as much as discrimination. The intended users are "
         "clinicians and screening staff deciding whether to add a hemoglobin test. Because anemia is more common in "
         "women and older adults and varies by income and region [1,7,8], such a model must also perform acceptably "
         "across sociodemographic groups.")
p = find("The Korea National Health and Nutrition Examination Survey (KNHANES) and the US")
set_text(p, p.text.split(" The main contribution of the present study")[0]
         + " The present study therefore developed and validated a model for anemia risk flagging across time and "
           "countries and evaluated it from a clinical perspective: how many hemoglobin tests are needed, which types "
           "of anemia are detected or missed, and how much local recalibration is needed before use in a new "
           "population.")
p = find("The study aimed to (1) develop ML models")
t = p.text.replace(
    "and (4) evaluate discrimination, calibration, clinical utility, explainability, and a 3-level risk "
    "classification in temporal (KNHANES) and external (NHANES) validation.",
    "(4) evaluate discrimination, calibration, clinical utility, explainability, and a 3-level risk classification "
    "in temporal (KNHANES) and external (NHANES) validation; and (5) quantify the clinical yield of risk flagging, "
    "that is, the detection of clinically relevant types of anemia and the testing workload compared with simple "
    "demographic testing rules.")
assert "(5) quantify" in t
set_text(p, t)

# ----------------------------------------------------------------- methods: clinical yield
software = find("Analyses were performed in Python (version 3.13.12")
h_tmpl = find("Explainability, Additional, and Post Hoc Analyses")
posthoc_methods = find("After the validation results were known")
h = insert_after(posthoc_methods._p, h_tmpl, "Clinical Yield Analysis", style=h_tmpl.style.name)
for r in h.runs:
    r.font.size = h_tmpl.runs[0].font.size; r.font.name = h_tmpl.runs[0].font.name
m1 = insert_after(h._p, software,
    "To express model performance in clinical terms, a post hoc clinical yield analysis was performed in the "
    "temporal (KNHANES 2021-2023) and external (NHANES) validation cohorts after the main results were known, and "
    "KNHANES 2024, released after the protocol was written, was added as a further temporal validation cohort. All "
    "cohorts were rebuilt from the raw survey files with the published harmonization code, reproducing the study "
    "samples exactly; KNHANES 2024 was harmonized in the same way, with sleep duration derived from weekday bedtimes "
    "and wake times as in 2021. The frozen development imputation models were regenerated from KNHANES 2013-2020 "
    "with the published code and random seeds and applied unchanged, and predicted risks were computed from the "
    "published equations (Multimedia Appendix 4), before and, in NHANES, after the logistic recalibration described "
    "under Model Updating. The reported validation results were reproduced to within 0.001 AUROC and 0.2 percentage "
    "points of sensitivity; the small differences reflect thresholds rounded to 4 decimal places.")
m2 = insert_after(m1._p, software,
    "Clinically relevant targets were moderate or severe anemia (hemoglobin <11.0 g/dL) and severe anemia "
    "(<8.0 g/dL) [22]; microcytic anemia (mean corpuscular volume [MCV] <80 fL); anemia with eGFR <60 "
    "mL/min/1.73 m²; and, in NHANES, iron-deficiency anemia in nonpregnant women aged 20-49 years with measured "
    "serum ferritin (2015-2018 and 2021-2023; ferritin <15 µg/L, and <30 µg/L as an alternative definition) [63] "
    "and anemia in participants not reporting treatment for anemia in the past 3 months. Ferritin was not measured "
    "in KNHANES 2013-2024. Detection was also examined by access to care: in KNHANES, by self-reported "
    "participation in a health examination in the previous 2 years, which identifies people outside the national "
    "screening program, and in NHANES, by having a usual source of health care. For each target, the proportions "
    "flagged (intermediate or high risk) and classified as high risk were estimated with Wilson 95% CIs. The "
    "testing workload per 1000 adults (tests, anemia cases detected and missed, and moderate or severe cases "
    "missed) was compared with testing everyone and with 2 demographic testing rules: testing women aged 20-49 "
    "years and adults aged ≥65 years, and testing all women and adults aged ≥65 years. Differences between "
    "strategies were estimated with 1000 participant-level bootstrap resamples. Performance and yield were also "
    "assessed in clinically defined target groups in whom routine chemistry is commonly drawn or in whom anemia "
    "warrants evaluation: adults under chronic disease follow-up (self-reported diagnosed hypertension, diabetes, "
    "dyslipidemia, or chronic kidney disease), adults with diabetes, adults aged ≥65 years, and men and "
    "postmenopausal women, with the number of tests needed per moderate or severe case detected. Analyses were "
    "unweighted, as in the "
    "main analysis, and used Python (version 3.11.4) with scikit-learn (version 1.9.0), pandas (version 3.0.3), "
    "and statsmodels (version 0.14.6).")

# ----------------------------------------------------------------- results: 2024 validation, clinical yield + tables
R = pd.read_excel(RES, sheet_name="detection")
St = pd.read_excel(RES, sheet_name="strategies")

normal_tmpl = find("In temporal validation, both models underpredicted")
insert_after(find("The final Tier A model achieved an AUROC of 0.777")._p, normal_tmpl,
    "In a post hoc additional temporal validation in KNHANES 2024 (Tier A n=5787 with 616 anemia cases; Tier B "
    "n=5597 with 589 cases), the frozen models reached AUROCs of 0.752 (95% CI 0.733-0.769; Tier A) and 0.800 "
    "(95% CI 0.784-0.817; Tier B), with O/E ratios of 1.12 (95% CI 1.04-1.20) and 1.31 (95% CI 1.22-1.40) and "
    "calibration slopes of 0.90 for both; at the development thresholds, sensitivities were 77.9% and 72.5%, with "
    "43.9% and 32.5% of participants flagged.")

ph_heading = find("Post Hoc Analyses")
anchor = find("In refitted analyses, sex interactions")._p   # clinical yield goes after the post hoc section (after Table 4)
h2 = insert_after(anchor, ph_heading, "Clinical Yield of Risk Flagging", style=ph_heading.style.name)
for r in h2.runs:
    r.font.size = ph_heading.runs[0].font.size; r.font.name = ph_heading.runs[0].font.name
r1 = insert_after(h2._p, normal_tmpl,
    "In the post hoc clinical yield analysis, both frozen models flagged a larger share of clinically relevant "
    "anemia than of mild anemia in both countries (Table 5). In KNHANES 2021-2023, Tier B flagged 87.4% (95% CI "
    "84.1-90.1) of moderate or severe anemia, 82.6% (95% CI 77.0-87.0) of microcytic anemia, and 97.9% (95% CI "
    "94.8-99.2) of anemia with eGFR <60 mL/min/1.73 m², and Tier A flagged 90.7%, 82.2%, and 92.6%. In NHANES, "
    "Tier B flagged 85.7% (95% CI 81.4-89.2) of moderate or severe anemia, 15 of 16 severe cases, 82.4% (95% CI "
    "75.3-87.8) of iron-deficiency anemia in women aged 20-49 years, and 95.8% (95% CI 92.6-97.6) of anemia with "
    "reduced eGFR; Tier A flagged 81.1%, 33 of 42, 81.2%, and 86.5%. After logistic recalibration in NHANES, Tier B "
    "flagged 80.6% of all anemia, 93.2% of moderate or severe anemia, 96.5% of iron-deficiency anemia, and 97.7% of "
    "anemia with reduced eGFR (Tier A: 83.1%, 89.9%, 95.5%, and 93.8%). In KNHANES 2021-2023, 29.8% of "
    "participants with anemia and known screening status had not had a health examination in the previous 2 years; "
    "in this group, Tier A flagged 81.4% (95% CI 77.8-84.6) and Tier B 78.7% of anemia cases. In NHANES, detection "
    "was lowest in participants without a usual source of health care (Tier A 57.3%; Tier B 51.9%).")
r2 = insert_after(r1._p, normal_tmpl,
    "The risk categories concentrated clinically relevant anemia. The Tier B high-risk category comprised 12.9% "
    "(KNHANES 2021-2023) and 12.5% (NHANES) of participants but 61.8% and 59.7% of moderate or severe cases, with a "
    "moderate or severe anemia prevalence of 14.4% and 12.2%; in NHANES, 20.6% of women aged 20-49 years in this "
    "category had iron-deficiency anemia. In the Tier B low-risk category (64.4% and 68.8% of participants), the "
    "prevalence of moderate or severe anemia was 0.6% and 0.5%, and that of iron-deficiency anemia among NHANES "
    "women aged 20-49 years was 3.0% (0.9% after recalibration). For Tier A, the low-risk category had moderate or "
    "severe anemia prevalences of 0.5% (KNHANES) and 1.0% (NHANES).")
r3 = insert_after(r2._p, normal_tmpl,
    "Compared with testing women aged 20-49 years and adults aged ≥65 years (528 and 501 tests per 1000 adults in "
    "the Tier B samples of KNHANES 2021-2023 and NHANES), the frozen Tier B model required 171 (95% CI 164-180) and "
    "189 (95% CI 179-198) fewer tests per 1000 adults (356 and 312 per 1000) and detected the same number of "
    "moderate or severe cases (difference -0.1 per 1000, 95% CI -1.3 to 1.1, and 0.5 per 1000, 95% CI -0.7 to "
    "1.9) (Table 6). Detection of all anemia was lower by 6.4 cases per 1000 (95% CI 3.8-8.8) in KNHANES, mainly "
    "mild anemia, and did not differ in NHANES (-0.8 per 1000, 95% CI -3.9 to 2.1). Tier A required 76 (95% CI "
    "70-82) and 93 (95% CI 88-99) fewer tests per 1000 adults than this rule, with no significant difference in "
    "detection. Compared with testing all women and adults aged ≥65 years (649 tests per 1000 in NHANES), the "
    "recalibrated Tier B model required 235 (95% CI 226-244) fewer tests per 1000 adults, detected 4.2 (95% CI "
    "1.7-6.7) fewer anemia cases per 1000, and detected the same number of moderate or severe cases (difference "
    "-0.1 per 1000, 95% CI -1.0 to 0.7). Testing everyone required 8.8 (KNHANES) and 10.2 (NHANES) tests per "
    "anemia case detected, compared with 4.2 and 4.4 with the frozen Tier B model and 2.7 and 2.9 in its high-risk "
    "category.")

# Table 5 and 6 built from scratch, styled like Table 4
tbl4 = d.tables[9]
cap_tmpl = find("Table 4. Post hoc performance")
foot_tmpl = find("aPost hoc analysis. Thresholds were fixed")


def border(tc, sides):
    tcPr = tc.get_or_add_tcPr()
    b = OxmlElement("w:tcBorders")
    for s in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{s}")
        if s in sides:
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "8"); e.set(qn("w:space"), "0"); e.set(qn("w:color"), "000000")
        else:
            e.set(qn("w:val"), "nil")
        b.append(e)
    tcPr.append(b)


def make_table(after_el, header, rows, widths):
    t = d.add_table(rows=0, cols=len(header))
    t._tbl.remove(t._tbl.tblPr)
    t._tbl.insert(0, copy.deepcopy(tbl4._tbl.tblPr))
    grid = t._tbl.tblGrid
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(w))

    def fill(cells, values, bold=False, sides=()):
        for i, (c, v) in enumerate(zip(cells, values)):
            c.width = docx.shared.Twips(widths[i])
            p = c.paragraphs[0]
            p.paragraph_format.space_after = 0
            p.paragraph_format.line_spacing = 1.0
            if i > 0:
                p.alignment = 1
            add_text(p, str(v), bold=bold)
            border(c._tc, sides)

    fill(t.add_row().cells, header, bold=True, sides=("top", "bottom"))
    for row in rows:
        if isinstance(row, str):
            cells = t.add_row().cells
            m = cells[0].merge(cells[-1])
            m.width = docx.shared.Twips(sum(widths))
            p = m.paragraphs[0]; p.paragraph_format.space_after = 0
            add_text(p, row, bold=True); border(m._tc, ())
        else:
            fill(t.add_row().cells, row)
    after_el.addnext(t._tbl)
    return t


def det(tier, cohort, ver, target):
    r = R[(R.tier == tier) & (R.cohort == cohort) & (R.version == ver) & (R.target == target)]
    return r.iloc[0] if len(r) else None


common = [("All anemia", "All anemia"), ("Mild anemia", "Mild anemia"),
          ("Moderate or severe anemia", "Moderate or severe anemia"), ("Severe anemia", "Severe anemia"),
          ("Microcytic anemia", "Microcytic anemia"), ("Anemia with eGFR <60", "Anemia with eGFR <60 mL/min/1.73 m²")]
sections = [("KNHANES 2021-2023 (temporal validation)", "KNHANES 2021-2023",
             common + [("Anemia, no health screening in past 2 y", "Anemia, no health examination in past 2 y")]),
            ("NHANES (external validation)", "NHANES",
             common + [("IDA ferritin <15", "Iron-deficiency anemia, women 20-49 y (ferritin <15 µg/L)"),
                       ("IDA ferritin <30", "Iron-deficiency anemia, women 20-49 y (ferritin <30 µg/L)"),
                       ("Anemia without treatment", "Anemia without treatment for anemia"),
                       ("Anemia, no usual source of care", "Anemia, no usual source of care")])]
rows5 = []
for title, cohort, tg in sections:
    rows5.append(title)
    for key, label in tg:
        a_f, a_r = det("A", cohort, "frozen", key), det("A", cohort, "recalibrated", key)
        b_f, b_r = det("B", cohort, "frozen", key), det("B", cohort, "recalibrated", key)
        rows5.append([label, f"{int(a_f.n_cases):,}", a_f.flagged, a_r.flagged if a_r is not None else "—",
                      f"{int(b_f.n_cases):,}", b_f.flagged, b_r.flagged if b_r is not None else "—"])

cap5 = insert_after(r3._p, cap_tmpl)
add_text(cap5, "Table 5. ", bold=True)
add_text(cap5, "Post hoc clinical yield: proportion of clinically relevant anemia flagged by the final models in "
               "temporal and external validation")
cap5.add_run("a").font.superscript = True
add_text(cap5, ".")
t5 = make_table(cap5._p, ["Anemia type", "Tier A cases, n", "Tier A frozen, % (95% CI)", "Tier A recalibrated, % (95% CI)",
                          "Tier B cases, n", "Tier B frozen, % (95% CI)", "Tier B recalibrated, % (95% CI)"],
                rows5, [2200, 750, 1300, 1350, 750, 1300, 1350])
f5 = insert_after(t5._tbl, foot_tmpl)
f5.add_run("a").font.superscript = True
add_text(f5, "Post hoc analysis. Korea National Health and Nutrition Examination Survey (KNHANES) 2021-2023: Tier A "
             "n=16,313; Tier B fasting sample n=15,849. National Health and Nutrition Examination Survey (NHANES): "
             "Tier A n=26,011; Tier B fasting sample n=12,037. Flagged: predicted risk at or above the "
             "development-derived 80%-sensitivity threshold (Tier A 7.97%; Tier B 7.85%), that is, intermediate or "
             "high risk. Recalibrated: the NHANES logistic recalibration reported under Model Updating, applied with the "
             "same thresholds (not applicable in KNHANES). Moderate or severe anemia: hemoglobin (Hb) <11.0 g/dL; "
             "severe anemia: Hb <8.0 g/dL. Health examination: self-reported participation in a health examination "
             "in the previous 2 years. Iron-deficiency anemia: anemia with serum ferritin below the stated cutoff in "
             "nonpregnant women aged 20-49 years with measured ferritin (NHANES 2015-2018 and 2021-2023). Treatment: "
             "self-reported treatment for anemia in the past 3 months. Usual source of care: self-reported routine "
             "place for health care. 95% CIs are Wilson intervals. eGFR: estimated glomerular filtration rate.")


def half_up(x):
    return str(int(Decimal(str(x)).quantize(Decimal("1"), ROUND_HALF_UP)))


def srow(tier, cohort, ver, strategy, label):
    r = St[(St.tier == tier) & (St.cohort == cohort) & (St.version == ver) & (St.strategy == strategy)].iloc[0]
    return [label, half_up(r.tested), f"{r.detected:.1f}", f"{r.missed:.1f}", f"{r.missed_modsev:.1f}",
            f"{r.sens:.1f}", f"{r.tests_per_case:.1f}"]


rows6 = []
for cohort, label_c in [("KNHANES 2021-2023", "KNHANES 2021-2023"), ("NHANES", "NHANES")]:
    for tier in "AB":
        n = {("KNHANES 2021-2023", "A"): "16,313", ("KNHANES 2021-2023", "B"): "15,849",
             ("NHANES", "A"): "26,011", ("NHANES", "B"): "12,037"}[(cohort, tier)]
        rows6.append(f"{label_c}, Tier {tier} sample (n={n})")
        rows6 += [srow(tier, cohort, "frozen", "Test all", "Test all"),
                  srow(tier, cohort, "frozen", "Women 20-49 + >=65", "Women aged 20-49 y and adults aged ≥65 y"),
                  srow(tier, cohort, "frozen", "All women + >=65", "All women and adults aged ≥65 y"),
                  srow(tier, cohort, "frozen", "Intermediate or high", f"Tier {tier} frozen, intermediate or high risk"),
                  srow(tier, cohort, "frozen", "High only", f"Tier {tier} frozen, high risk only")]
        if cohort == "NHANES":
            rows6.append(srow(tier, cohort, "recalibrated", "Intermediate or high",
                              f"Tier {tier} recalibrated, intermediate or high risk"))
cap6 = insert_after(f5._p, cap_tmpl)
add_text(cap6, "Table 6. ", bold=True)
add_text(cap6, "Post hoc testing workload per 1000 adults: risk-based flagging versus demographic testing rules")
cap6.add_run("a").font.superscript = True
add_text(cap6, ".")
t6 = make_table(cap6._p, ["Strategy", "Tested", "Anemia detected", "Anemia missed", "Moderate or severe missed",
                          "Sensitivity, %", "Tests per case detected"],
                rows6, [2750, 800, 950, 950, 1100, 1250, 1200])
f6 = insert_after(t6._tbl, foot_tmpl)
f6.add_run("a").font.superscript = True
add_text(f6, "Post hoc analysis. Values are per 1000 adults in each sample unless stated. Risk-based strategies test "
             "participants at or above the development-derived thresholds (intermediate or high risk: Tier A 7.97%, "
             "Tier B 7.85%; high risk: Tier A 19.48%, Tier B 19.01%). Moderate or severe anemia: hemoglobin "
             "<11.0 g/dL. Bootstrap 95% CIs for differences between strategies are given in the text. KNHANES: Korea "
             "National Health and Nutrition Examination Survey; NHANES: National Health and Nutrition Examination "
             "Survey.")

# Table 7: clinically defined target groups (Tier B frozen)
TG = pd.read_excel(RES, sheet_name="target_groups")
r4 = insert_after(r3._p, normal_tmpl,
    "Yield was highest in the groups in whom routine chemistry is usually drawn (Table 7). Tier B discrimination in "
    "clinically defined target groups was similar to that in all adults (AUROC 0.756-0.832). In adults under "
    "chronic disease follow-up (diagnosed hypertension, diabetes, dyslipidemia, or chronic kidney disease; 41.0% of "
    "KNHANES and 56.4% of NHANES participants), Tier B flagged 90.4% (95% CI 85.4-93.7) and 93.3% (95% CI "
    "88.8-96.0) of moderate or severe anemia while flagging 40.5% and 34.6% of participants. In adults with "
    "diabetes, anemia prevalence was 18.0% and 17.2%, and Tier B flagged 94.9% (95% CI 87.7-98.0; 75/79) and 97.6% "
    "(95% CI 91.7-99.3; 82/84) of moderate or severe anemia; its high-risk category required 7.9 and 7.5 tests per "
    "moderate or severe case detected, compared with 23.9 and 20.5 when testing all adults with diabetes. In men "
    "and postmenopausal women, Tier B reached AUROCs of 0.832 and 0.816 and flagged 23.3% and 19.2% of participants, "
    "capturing 84.9% and 84.0% of moderate or severe anemia; testing everyone in this group required 57.4 and 71.7 "
    "tests per moderate or severe case, compared with 7.4 and 9.2 in the Tier B high-risk category. Among all "
    "adults, the Tier B high-risk category required 7.0 (95% CI 6.3-7.8) and 8.2 (95% CI 7.2-9.4) tests per "
    "moderate or severe case, compared with 33.3 and 39.1 for testing everyone. Tier A flagged 96.4% and 90.5% of "
    "moderate or severe anemia in adults with diabetes and 93.2% and 92.9% in adults aged ≥65 years.")
GROUPS = [("All adults", "All adults"), ("Chronic disease follow-up", "Chronic disease follow-up"),
          ("Diabetes", "Diabetes"), ("Aged >=65 y", "Aged ≥65 y"),
          ("Men and postmenopausal women", "Men and postmenopausal women")]
rows7 = []
for cohort, title in [("KNHANES 2021-2023", "KNHANES 2021-2023 (temporal validation)"),
                      ("NHANES", "NHANES (external validation)")]:
    rows7.append(title)
    for key, label in GROUPS:
        r = TG[(TG.tier == "B") & (TG.cohort == cohort) & (TG.group == key)].iloc[0]
        rows7.append([label, f"{int(r.n):,}", f"{r.anemia_pct:.1f}", f"{int(r.modsev_n)} ({r.modsev_pct:.1f})",
                      f"{r.auroc:.3f}", f"{r.flagged_pct:.1f}",
                      f"{r.sens_ms:.1f} ({r.sens_ms_lo:.1f}-{r.sens_ms_hi:.1f})",
                      f"{r.tpc_all:.1f} vs {r.tpc_high:.1f} ({r.tpc_high_lo:.1f}-{r.tpc_high_hi:.1f})"])
cap7 = insert_after(f6._p, cap_tmpl)
add_text(cap7, "Table 7. ", bold=True)
add_text(cap7, "Post hoc performance and yield of the frozen Tier B model in clinically defined target groups")
cap7.add_run("a").font.superscript = True
add_text(cap7, ".")
t7 = make_table(cap7._p, ["Target group", "n", "Anemia, %", "Moderate or severe anemia, n (%)", "AUROC",
                          "Flagged, %", "Moderate or severe anemia flagged, % (95% CI)",
                          "Tests per moderate or severe case: test all vs high risk (95% CI)"],
                rows7, [1500, 750, 950, 1050, 950, 950, 1560, 1650])
f7 = insert_after(t7._tbl, foot_tmpl)
f7.add_run("a").font.superscript = True
add_text(f7, "Post hoc analysis in the Tier B fasting samples (KNHANES 2021-2023, n=15,849; NHANES, n=12,037). Chronic "
             "disease follow-up: self-reported physician-diagnosed hypertension, diabetes, dyslipidemia, or chronic "
             "kidney disease. Diabetes: self-reported physician-diagnosed diabetes. Postmenopausal: self-reported "
             "menopause. AUROC for any anemia within the group. Flagged: predicted risk ≥7.85% (intermediate or high "
             "risk); high risk: ≥19.01%. Moderate or severe anemia: hemoglobin <11.0 g/dL; Wilson 95% CIs. Tests per "
             "moderate or severe case: participants tested divided by moderate or severe cases detected, when testing "
             "everyone in the group or only those at high risk (bootstrap 95% CI, 1000 resamples). AUROC: area under "
             "the receiver operating characteristic curve; KNHANES: Korea National Health and Nutrition Examination "
             "Survey; NHANES: National Health and Nutrition Examination Survey.")


# ----------------------------------------------------------------- results: condensed post hoc section
set_text(find("In post hoc analyses, 41.2% (Tier A)"),
    "In further post hoc analyses, 41.2% (Tier A) and 54.9% (Tier B) of NHANES participants had at least 1 "
    "continuous predictor value outside the development 1st-99th percentiles, mainly for waist circumference and "
    "BMI, but truncating inputs raised the NHANES calibration slope by only 0.033 and 0.074 (Table S15 in Multimedia "
    "Appendix 1). Without subgroup-specific thresholds, Tier A flagged 84.8% (temporal) and 70.3% (NHANES) of "
    "premenopausal women, with specificities of 16.5% and 31.8% (Table 4). Survey-weighted Tier A O/E ratios were "
    "0.85 in NHANES 2011-2018 and 1.29 in NHANES 2021-2023, and the survey-weighted sensitivity in NHANES 2021-2023 "
    "was 60.2% (Tier B, 63.0%). Recalibration fitted in NHANES 2011-2018 corrected the Tier A slope in 2021-2023 "
    "(0.67 to 1.03) but left underprediction (O/E 1.11). After cross-validated recalibration, the O/E ratio in "
    "non-Hispanic Black adults remained 1.91 (Tier A) and 1.55 (Tier B), overprediction in non-Hispanic White adults "
    "increased (Tier A O/E 0.73 to 0.65), and Tier A flagged 89.0% of premenopausal women.")
set_text(find("Tier A had a higher net benefit than testing all and the baseline model"),
    "In decision curve analysis, Tier A had a higher net benefit than testing all and the baseline model at "
    "thresholds of 3%-30% (temporal) and 4%-30% (NHANES), but its gain over the baseline model at a 10% threshold "
    "was small (0.006-0.008), whereas that of Tier B was larger (0.018 in NHANES). In premenopausal women, Tier A "
    "showed no clear net benefit over testing all or over the baseline model, whereas Tier B exceeded the baseline "
    "model. In non-Hispanic Black adults (anemia prevalence 21.5%), Tier A exceeded testing all only at thresholds "
    "of 19% or higher (Table S15 in Multimedia Appendix 1; Figure S7 in Multimedia Appendix 2). Design-based CIs "
    "were similar to participant-level CIs, and all cohorts exceeded the post hoc sample size requirements.")
set_text(find("In refitted analyses, sex interactions"),
    "In refitted analyses, sex interactions and sex-stratified models changed the AUROC in premenopausal women by "
    "-0.011 to 0.003 (Table S16 in Multimedia Appendix 1). Removing HbA1c lowered the Tier B AUROC by 0.007-0.008 "
    "overall and by 0.032-0.034 in premenopausal women, but Tier B still exceeded Tier A in paired participants "
    "(0.787 vs 0.729 in NHANES). Smoking-adjusted hemoglobin, alternative menopause definitions, model-specific "
    "imputation, and removal of BMI changed the AUROC by at most 0.014. Excluding NHANES participants treated for "
    "anemia (17.8% of cases) changed the Tier A AUROC from 0.733 to 0.726, and aggregate performance was stable "
    "across imputation chains (AUROC variation ≤0.005), although screening decisions changed for 0.4%-1.1% of "
    "participants (Table S17 in Multimedia Appendix 1).")
delete(find("In NHANES, Tier A detected 66.6% of mild"))

# ----------------------------------------------------------------- discussion
set_text(find("In the present cross-national study of 87,271 adults"),
    "In this study of 87,271 adults from 2 national surveys, an ML development framework selected a transparent "
    "spline logistic regression model that flagged adults at increased risk of anemia from routine non-CBC data, with "
    "consistent discrimination over time and across countries (Tier B AUROC 0.800 in later Korean survey years and "
    "0.795 in US adults; Tier A 0.765 and 0.733), and discrimination was maintained in KNHANES 2024. The clinical "
    "yield was greater than the AUROCs suggest, because the models preferentially flagged clinically relevant anemia: "
    "in both countries, the frozen Tier B model flagged 86%-87% of moderate or severe anemia and more than 95% of "
    "anemia with reduced kidney function, and, compared with a simple demographic testing rule, it needed about "
    "one-third fewer tests while detecting the same number of moderate or severe cases. After recalibration in US "
    "adults, Tier B flagged 93% of moderate or severe anemia and 97% of iron-deficiency anemia in women of "
    "reproductive age while testing 41% of adults. Routine chemistry "
    "provided most of this value; the nonlaboratory Tier A model added only modest efficiency over age, sex, and "
    "menopausal status.")
set_text(find("Tuned ML algorithms gained at most 0.011 AUROC"),
    "The models required local recalibration before use in US adults (calibration slope 0.66-0.72 before "
    "recalibration), and performance remained lower in premenopausal women and miscalibrated in non-Hispanic Black "
    "adults after recalibration. All 3 prespecified benchmarks were met on the basis of point estimates, with the "
    "Tier B temporal AUROC at the margin of the 0.80 benchmark (95% CI 0.790-0.810). Tuned ML algorithms gained at "
    "most 0.011 AUROC over spline logistic regression.")

set_text(find("The 2 tiers suit different settings."),
    "The 2 tiers address different clinical settings. Tier B is intended for the common situation in which routine "
    "chemistry, such as a lipid profile, HbA1c, liver enzymes, and creatinine, is drawn without a CBC, for example "
    "in primary care check-ups and diabetes or lipid follow-up in the United States. Because these inputs are "
    "already in the electronic health record, Tier B could run automatically and prompt the clinician to add a CBC "
    "to the same or the next blood draw without additional burden for the patient. The yield was highest in exactly "
    "these patients: in adults with diabetes, Tier B flagged 95%-98% of moderate or severe anemia, and testing its "
    "high-risk category required 8 tests per moderate or severe case detected, compared with 21-24 when testing all "
    "adults with diabetes (Table 7). Detecting anemia in diabetes care matters beyond the anemia itself, because "
    "anemia and its causes alter HbA1c, on which glycemic management depends [57], and anemia in diabetes often "
    "reflects early kidney disease [55]. Tier A needs only a "
    "questionnaire and basic measurements and is intended for settings without blood testing, such as community, "
    "occupational, pharmacy, or telehealth screening; in Korea, where national health screening includes "
    "hemoglobin, its role is limited to people outside that program. That group is not small: about 30% of Korean "
    "adults with anemia had not had a health examination in the previous 2 years, and Tier A flagged 81% of them. "
    "Neither model adds information where hemoglobin is already measured.")
set_text(find("Over the demographic baseline model, however"),
    "The 3 risk categories translate into practical actions. High risk (Tier B: 12%-13% of adults in both "
    "countries, of whom about 1 in 3 had anemia and 1 in 7 to 1 in 8 moderate or severe anemia, and 1 in 5 US women "
    "aged 20-49 years iron-deficiency anemia) "
    "warrants a hemoglobin test at the current encounter; intermediate risk warrants adding a hemoglobin test to the "
    "next blood draw or routine visit; and low risk warrants no additional testing unless symptoms or other clinical "
    "indications are present. For example, a hypothetical 72-year-old man with hypertension and diabetes had "
    "predicted risks of 31.7% (Tier A) and 45.3% (Tier B), both high risk, whereas a hypothetical 45-year-old "
    "premenopausal woman without comorbidities had predicted risks of 24.1% (high risk) and 17.6% (intermediate "
    "risk). The flagged cases are clinically actionable: anemia with reduced eGFR indicates renal anemia that "
    "affects CKD management [55], and iron-deficiency anemia, which the models flagged in most affected women, calls "
    "for evaluation of blood loss and iron repletion [5].")
set_text(find("Missing or implausible inputs should be remeasured"),
    "Several cautions apply. First, the frozen models underpredicted risk in US adults and need local recalibration; "
    "the published recalibration equations restored a sensitivity of 80%-84% at the development thresholds, but "
    "recalibration did not transfer fully across survey periods and should be repeated for each target population. "
    "Second, the low-risk category was not free of anemia (prevalence 3%-5%), and Tier A missed about 1 in 5 "
    "moderate or severe cases before recalibration; the models are intended to add tests for people who would "
    "otherwise not be tested, not to withhold testing from people with symptoms or a clinical indication. Third, in "
    "non-Hispanic Black adults, who had the highest anemia prevalence, the models underpredicted risk even after "
    "recalibration and should not be used to forgo testing; in premenopausal women, Tier A flagged most women and "
    "offered little triage, so a low threshold for testing, or Tier B where chemistry is available, is preferable. "
    "Fourth, detection was lowest in adults without a usual source of care (52%-57%), the group least likely to be "
    "tested opportunistically, and lower thresholds may be needed in community outreach. The 7-predictor "
    "parsimonious Tier A model lost discrimination in NHANES (AUROC 0.705 vs 0.733) and would require separate "
    "validation as a stand-alone calculator. Missing or implausible inputs should be remeasured where possible; "
    "otherwise, imputation requires regenerating the development imputation models from KNHANES data with the "
    "published code.")

p = find("Fifth, only the top 3 nonreference algorithms")
add_text(p, " The clinical yield analysis and the KNHANES 2024 validation were post hoc; ferritin was measured "
         "only in NHANES women of reproductive age in selected cycles, anemia etiology was otherwise not ascertained, "
         "treatment for anemia and health examination participation were self-reported, and the published thresholds "
         "were rounded to 4 decimal places.")
set_text(find("Future work should validate and locally recalibrate"),
    "Future work should evaluate an electronic health record–embedded version of Tier B prospectively after local "
    "recalibration, including its effect on CBC ordering, newly diagnosed iron-deficiency and kidney-related anemia, "
    "and cost-effectiveness compared with universal or opportunistic CBC testing. Adding predictors such as "
    "menstrual history, diet, or point-of-care measures may improve performance in premenopausal women.")
set_text(find("Prediction models developed from Korean national survey data"),
    "A machine learning development framework yielded a transparent logistic regression model that flags adults at "
    "increased risk of anemia from routine non-CBC data in Korean and US national survey populations. With routine "
    "chemistry, the model captured most moderate or severe and kidney-related anemia in both countries while "
    "requiring about one-third fewer hemoglobin tests than a demographic testing rule, and after local "
    "recalibration it captured nearly all iron-deficiency anemia in US women of reproductive age, "
    "supporting its use to prompt targeted CBC testing when chemistry is drawn without a CBC. The nonlaboratory model "
    "added modest value, and lower performance in premenopausal women and miscalibration in non-Hispanic Black adults "
    "require attention. Prospective evaluation of the effect on testing and clinical outcomes is needed before "
    "routine use.")

p = find("KNHANES data are available from the Korea Disease Control")
add_text(p, " The code of the post hoc clinical yield analysis, including the KNHANES 2024 validation, is available at "
         "https://github.com/jmyoun07/anemia-risk-flagging-clinical-yield under the MIT License.")
ab = find("LP: linear predictor")
insert_after(ab._p, ab, "MCV: mean corpuscular volume")

# ----------------------------------------------------------------- Figure 2: add KNHANES 2024 (post hoc)
from PIL import Image
orig_fig = (FOLDER / "Figure2_original.jpg").read_bytes()
new_fig = (FOLDER / "Figure2.jpg").read_bytes()
w_px, h_px = Image.open(FOLDER / "Figure2.jpg").size
rids = [rid for rid, rel in d.part.rels.items() if "image" in rel.reltype and rel.target_part.blob == orig_fig]
assert len(rids) == 1, rids
d.part.rels[rids[0]].target_part._blob = new_fig
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
for blip in body.iter(f"{{{A_NS}}}blip"):
    if blip.get(f"{{{R_NS}}}embed") != rids[0]:
        continue
    drawing = blip
    while drawing.tag not in (f"{{{WP_NS}}}inline", f"{{{WP_NS}}}anchor"):
        drawing = drawing.getparent()
    ext = drawing.find(f"{{{WP_NS}}}extent")
    cx = int(ext.get("cx")); cy = str(round(cx * h_px / w_px))
    ext.set("cy", cy)
    for e in drawing.iter(f"{{{A_NS}}}ext"):
        if e.get("cx") == str(cx):
            e.set("cy", cy)
cap = [Paragraph(e, ph_heading._parent) for e in body.iter(qn("w:p"))]
cap = [c for c in cap if c.text.startswith("Figure 2. Flow diagram")]
assert len(cap) == 1
cap = cap[0]
hit = [r for r in cap.runs if "Missing predictors refer" in r.text]
assert len(hit) == 1
hit[0].text = hit[0].text.replace("Missing predictors refer",
    "KNHANES 2024 was added post hoc as an additional temporal validation cohort. Missing predictors refer")
p = find("The development cohort included 44,947 KNHANES participants")
add_text(p, " The post hoc KNHANES 2024 cohort included 5787 participants (616; 10.6%) and its Tier B "
           "fasting cohort 5597 (589; 10.5%).")

# ----------------------------------------------------------------- references: replace 22, add 61-63, renumber
refs_heading = find("References")
ref_ps = []
el = refs_heading._p.getnext()
while el is not None and el.tag == qn("w:p"):
    pp = Paragraph(el, refs_heading._parent)
    if re.match(r"^\d+\. ", pp.text):
        ref_ps.append(pp)
    el = el.getnext()
ref_text = {int(p.text.split(".")[0]): p.text.split(". ", 1)[1] for p in ref_ps}
ref_text[22] = ("World Health Organization. Guideline on haemoglobin cutoffs to define anaemia in individuals and "
                "populations. Geneva: World Health Organization; 2024. URL: "
                "https://www.who.int/publications/i/item/9789240088542 [accessed 2026-12-06]")
ref_text[61] = ("US Preventive Services Task Force. Screening and supplementation for iron deficiency and iron "
                "deficiency anemia during pregnancy: US Preventive Services Task Force recommendation statement. JAMA. "
                "Sep 17, 2024;332(11):906-913. [doi: 10.1001/jama.2024.15196] [Medline: 39163015]")
ref_text[62] = ("Shin DW, Cho J, Park JH, Cho B. National General Health Screening Program in Korea: history, current "
                "status, and future direction: a scoping review. Precis Future Med. 2022;6(1):9-31. "
                "[doi: 10.23838/pfm.2021.00135]")
ref_text[63] = ("World Health Organization. WHO guideline on use of ferritin concentrations to assess iron status in "
                "individuals and populations. Geneva: World Health Organization; 2020. URL: "
                "https://www.who.int/publications/i/item/9789240000124 [accessed 2026-12-06]")

CIT = re.compile(r"\[(\d+(?:\s*[-–,]\s*\d+)*)\]")


def expand(s):
    out = []
    for part in s.split(","):
        part = part.strip()
        if "-" in part or "–" in part:
            a, b = re.split(r"[-–]", part)
            out += list(range(int(a), int(b) + 1))
        else:
            out.append(int(part))
    return out


def compress(nums):
    nums = sorted(set(nums)); out = []; i = 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(f"{nums[i]}-{nums[j]}" if j - i >= 2 else ",".join(map(str, nums[i:j + 1])))
        i = j + 1
    return ",".join(out)


def body_paragraphs():
    for el in body.iterchildren():
        if el is refs_heading._p:
            return
        if el.tag == qn("w:p"):
            yield Paragraph(el, refs_heading._parent)
        elif el.tag == qn("w:tbl"):
            for p in el.iter(qn("w:p")):
                yield Paragraph(p, refs_heading._parent)


order = []
for p in body_paragraphs():
    for m in CIT.finditer(p.text):
        for n in expand(m.group(1)):
            if n not in order:
                order.append(n)
uncited = [n for n in sorted(ref_text) if n not in order]
print("uncited references:", uncited)
order += uncited
new_of = {old: i + 1 for i, old in enumerate(order)}
for p in body_paragraphs():
    before = CIT.findall(p.text)
    for r in p.runs:
        if CIT.search(r.text):
            r.text = CIT.sub(lambda m: "[" + compress([new_of[n] for n in expand(m.group(1))]) + "]", r.text)
    if len(CIT.findall(p.text)) != len(before):
        raise ValueError("citation split across runs: " + p.text[:80])
# rewrite reference list
tmpl = ref_ps[0]
for p in ref_ps[1:]:
    delete(p)
set_text(tmpl, f"1. {ref_text[order[0]]}")
last = tmpl
for i, old in enumerate(order[1:], start=2):
    last = insert_after(last._p, tmpl, f"{i}. {ref_text[old]}")

out = FOLDER / "MN_FINAL_Anemia_revised.docx"
d.save(out)
print("saved", out, "references", len(order))
