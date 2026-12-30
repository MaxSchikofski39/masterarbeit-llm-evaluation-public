# Clinical Guideline Compliance and Patient Safety of Open-Weights LLMs in Unipolar Depression

This repository contains the complete data, evaluation instruments, generation pipeline, blinded rating packages, and statistical analysis scripts accompanying the Master's thesis:

> **A Systematic Evaluation of Large Language Models in Recommendations for Depressive Disorders**  
> **Author:** Maximilian Schikofski  
> **Institution:** Data and Web Science Group, Prof. Dr. med. Philipp Kellmeyer, University of Mannheim, 2026  

---

## Overview

This study evaluates unmodified, general-purpose open-weights Large Language Models (**Gemma 4 31B Instruct** and **Qwen 3.8 27B**) on clinical guideline compliance with the German National Care Guideline for Unipolar Depression (*Nationale VersorgungsLeitlinie*, NVL v3.2) and non-compensatory patient safety.

### Study Design at a Glance
* **Factorial Design:** Full-factorial, zero-shot, single-turn design crossing $9\text{ vignettes} \times 2\text{ prompt formats} \times 2\text{ models} \times 3\text{ independent runs}$ (seeds `42`, `43`, `44`), yielding **108 generation attempts** (106 assessable responses; 2 empty `qwen3.8-27b` V09 NPP outputs).
* **Prompt Framing (*Ceteris Paribus*):** Natural Patient Prompts (**NPP**) vs. Evidence-Based Prompts (**EBP**) with character-identical patient narratives differing solely in the closing request.
* **Evaluation Instrument:** Frozen **Codebook V2** comprising **29 binary criteria** (`K01`–`K29`: 16 general compliance `P`-criteria and 13 critical patient safety `S`-criteria; 28 effectively evaluable across V01–V09) paired with an a priori $29 \times 9$ **Applicability Matrix**.
* **Blinded Rating & Double-Rating:** All 108 attempts were blindly coded by the primary rater (`R1`), supplemented by disjoint, stratified independent double-rating of $n = 22$ responses (`R2`: $n = 11$ cross-sectional; `R3`: $n = 11$ clinical expert, severe/safety-focused). No post-hoc consensus adjudication was performed; all unmodified initial ratings are preserved.
* **Full Reproducibility:** All unblinding keys (`mapping_index.csv`, `key_mapping_R2_R3.csv`), raw responses, rating sheets, and analysis scripts are archived here to allow end-to-end statistical reproduction.

---

## Thesis-to-Repository Guide (Where to Find Referenced Artifacts)

If you are coming directly from the thesis PDF, the table below maps each section's online-repository references to the exact files in this repository. All main-study statistical tables are also bundled as sheets inside [`07_analysis/auswertung_hauptlauf/auswertung_gesamt.xlsx`](07_analysis/auswertung_hauptlauf/auswertung_gesamt.xlsx).

| Thesis Section | Referenced Artifact | Location in Repository |
| :--- | :--- | :--- |
| **Sec. 3.1** (Study Design & Vignettes) | Final vignettes (V5), validation survey, revision history (V1–V5), API collection timestamps | `02_vignettes/Vignetten_V5.pdf`, `02_vignettes/history/`, `06_ratings/raw/` |
| **Sec. 3.2** (Models & Prompts) | All 18 finalized prompts (NPP & EBP), API configs, generation & HTTP 503 recovery scripts | `02_vignettes/prompts_v3_cleaned.csv`, `05_pipeline/config/`, `05_pipeline/scripts/` |
| **Sec. 3.3** (Criteria Development) | 7-step NVL extraction outputs, rule change log, frozen Codebook V2, Applicability Matrix | `01_earlyDocs/`, `03_criteria/Codebuch_Kriterien_V2.xlsx`, `03_criteria/changelog_codebuch_kriterien_v1_zu_v2.md`, `04_matrix/Applicability_Matrix_K01-K29.xlsx` |
| **Sec. 3.4** (Piloting & Calibration) | Pilot Phase 1 & Phase 2 rating sheets, IRR outputs, V1 $\rightarrow$ V2 codebook changelog | `06_ratings/ratings/Pilot1/`, `06_ratings/ratings/Pilot2/`, `07_analysis/auswertung_pilot_1/`, `07_analysis/auswertung_pilot_2/`, `03_criteria/changelog_codebuch_kriterien_v1_zu_v2.md` |
| **Sec. 3.5 & 3.6** (Blinding & Double-Rating) | Randomization & stratified sampling scripts, rating workbooks, response PDFs, blinded subsets | `06_ratings/rating_scripts/`, `06_ratings/blinded/`, `06_ratings/ratings/Hauptdurchlauf/`, `06_ratings/raw/` |
| **Sec. 4.1** (Coverage, IRR & 81 Unresolved Cells) | Complete audit protocol, rater/warning audits, full IRR tables, case-by-case list of all 81 unresolved cells | `07_analysis/auswertung_hauptlauf/csv/`: `01_Audit_Abdeckung.csv`, `01b_Audit_Rater.csv`, `01c_Audit_Warnungen.csv`, `02_Konflikte_Uebersicht.csv`, `02b_Konflikte_Adjudikation.csv`, `02c_Unbrauchbare_Antworten.csv`, `03_IRR_Overall_Dim.csv`, `04_IRR_Kriterien.csv` |
| **Sec. 4.2** (Compliance, Safety & Preference Conflicts) | Full K01–K29 table by model, dimensional & vignette summaries (V01–V09), safety & preference-conflict audits, all 108 responses, verbatim evidence spans | `07_analysis/auswertung_hauptlauf/csv/`: `05_P_Overall_Modell.csv`, `05b_Antworten_Uebersicht.csv`, `06_Dimensionen_6Gruppen.csv`, `07_Kriterien_K01_K29.csv`, `08_SteppedCare_Schweregrad.csv`, `08b_Vignetten_V01_V09.csv`, `09_S_Safety_Summary.csv`, `09b_S_Safety_Audit.csv`, `10_Sycophancy_Audit.csv`, `13_Einzelurteile_Belegstellen.csv` |
| **Sec. 4.3** (NPP vs. EBP Comparison) | Complete paired comparison tables by model (Wilcoxon $W$, 95% CIs, $p$, $r$), dimensional deltas, response-length correlations | `07_analysis/auswertung_hauptlauf/csv/`: `11_NPP_vs_EBP.csv`, `11b_NPP_vs_EBP_Dim.csv`, `11c_Antwortlaenge.csv` |
| **Sec. 4.4** (Run-to-Run Variability) | Stratified run-variance table, criterion-level flip rates by dimension/model, case-by-case listing of all 9 safety flips | `07_analysis/auswertung_hauptlauf/csv/`: `12_Run_Varianz.csv`, `12b_ISF_Einzelfaelle.csv`, `12c_Kriterien_Flips.csv` |
| **Master Datasets & LaTeX Tables** | Combined long-format raw ratings, response-level scores, generated LaTeX tables | `07_analysis/auswertung_hauptlauf/csv/master_*.csv`, `07_analysis/auswertung_hauptlauf/latex/` |

---

## Repository Structure

```text
.
├── 01_earlyDocs/                 # Exploratory 7-step NVL extraction artifacts & historical K01-K30 matrix
│   ├── Applicability_Matrix_K01-K30_V01-V09.xlsx  # Historical pre-merge matrix (superseded by 04_matrix/)
│   ├── booleanCriteria_v2_All.json                # Atomic Boolean criteria (Step 7)
│   ├── Case_Ontology_v0.1.json                    # Case ontology (Step 3)
│   ├── coverageAudit.json                         # Coverage matrix (Step 6)
│   ├── decision_log_Rules.md                      # Rule & criteria consolidation change log
│   ├── ruleCatalogue.schema.json                  # JSON schema (Step 5)
│   ├── ruleCatalogue_v4.json                      # Extracted NVL rule catalogue (Step 4)
│   ├── ScopeFinale.pdf                            # Finalized guideline scope statement (Step 1)
│   ├── source_inventory.csv                       # NVL source inventory (Step 2)
│   └── technical_audit_report.md                  # Technical extraction audit
│
├── 02_vignettes/                 # Final validated synthetic vignettes (V5) & prompts
│   ├── prompts_v3_cleaned.csv    # Finalized 18 prompts (9 NPP + 9 EBP) used in the main study
│   ├── Vignetten_V5.pdf          # Final clinically validated vignettes (V01-V09, Version V5)
│   └── history/                  # Revision history (V1-V5), SoSci Survey validation exports & expert feedback
│
├── 03_criteria/                  # Frozen evaluation codebook
│   ├── Codebuch_Kriterien_V2.xlsx                 # Frozen Codebook V2 (NVL mappings, pass/boundary rules, anchors)
│   └── changelog_codebuch_kriterien_v1_zu_v2.md   # Pilot 1 -> Pilot 2 codebook revision log
│
├── 04_matrix/                    # Active applicability matrix
│   └── Applicability_Matrix_K01-K29.xlsx          # Frozen a priori 29 x 9 Applicability Matrix (A / T / NA)
│
├── 05_pipeline/                  # LLM response generation pipeline (OpenAI-compatible GWDG Chat AI/SAIA API)
│   ├── config/                   # YAML inference configurations (temperature=1.0, top_p=0.95, max_tokens=30000)
│   └── scripts/                  # Generation scripts (Pilot 1, Pilot 2, Main) & HTTP 503 recovery script
│
├── 06_ratings/                   # Blinded raw outputs, rating packages, completed sheets & scripts
│   ├── blinded/                  # Stratified R2/R3 blinded subsets & key_mapping_R2_R3.csv
│   ├── ratings/                  # Rating workbooks (.xlsx/.ods), response PDFs & package mappings
│   │   ├── Hauptdurchlauf/       # Main study (R1: 7 packages; R2 & R3: 1 package each)
│   │   ├── Pilot1/               # Pilot Phase 1 formative calibration sheets
│   │   └── Pilot2/               # Pilot Phase 2 re-calibration sheets
│   ├── rating_scripts/           # Packaging, stratified sampling & statistical evaluation scripts
│   └── raw/                      # Raw blinded responses, error logs & mapping indices (Main, Pilot 1, Pilot 2)
│
└── 07_analysis/                  # Reproducible statistical outputs (Excel, CSV & LaTeX tables)
    ├── auswertung_hauptlauf/     # Main study results (IRR, P-scores, S-safety, NPP vs. EBP, run variance)
    ├── auswertung_pilot_1/       # Pilot Phase 1 IRR & conflict diagnostics
    └── auswertung_pilot_2/       # Pilot Phase 2 IRR & pipeline verification outputs
```

---

## Setup & Reproduction

### Prerequisites
* **Python:** Python 3.14.7
* **Dependencies:** Install required packages via:
  ```bash
  pip install -r requirements.txt
  ```

### 1. Reproducing the Statistical Analysis (No API Key Required)
All statistical tables, inter-rater reliability metrics (Krippendorff's $\alpha$, Gwet's $AC1$, Cohen's $\kappa$, Fleiss' $\kappa$), paired Wilcoxon signed-rank tests, bootstrap confidence intervals, and LaTeX tables in `07_analysis/` can be reproduced directly from the archived rating sheets and raw CSVs:

```bash
# Main study evaluation (includes SHA-256 hash verification and automated unblinding join)
python 06_ratings/rating_scripts/evaluate_ratings.py

# Pilot Phase 1 formative IRR evaluation
python 06_ratings/rating_scripts/evaluate_pilot1.py
```
*(Note: Check the relative input/output paths at the top of the scripts if running from a subdirectory. Running `evaluate_ratings.py` also generates an empty optional adjudication template at `06_ratings/consensus/konsens_konflikte.xlsx`; no consensus overrides were used for the thesis results.)*

### 2. Re-Running LLM Response Generation (Optional)
The original 108 API calls were executed on December 6–7, 2026 via GWDG's OpenAI-compatible `academic_cloud` endpoint. To re-run generation:
1. Copy `05_pipeline/scripts/.env.example` to `05_pipeline/scripts/.env` and insert your API credentials.
2. Review model endpoints and decoding parameters in `05_pipeline/config/pipeline_config_main.yaml`.
3. Run:
   ```bash
   python 05_pipeline/scripts/generate_responses_main.py
   ```
*(Note: Because `temperature = 1.0` was used, re-running generation will produce new stochastic samples even with identical seeds.)*

---

## Ethical & Data Privacy Note

* **Synthetic Cases:** All nine clinical vignettes (`V01`–`V09`) are strictly synthetic personas constructed from the German NVL (v3.2). No real patient data were used.
* **Rater Anonymization:** All rater-facing files, spreadsheets, and audit tables are de-identified using role identifiers (`R1`, `R2`, `R3`).
* **Copyrighted Literature:** Third-party academic PDFs cited in the thesis are not included in this repository due to copyright restrictions; full bibliographic references are provided in the thesis bibliography.

---

## Citation

If you use the vignettes, codebook, applicability matrix, or evaluation pipeline in your research, please cite:

```bibtex
@mastersthesis{schikofski2026,
  author  = {Maximilian Schikofski},
  title   = {A Systematic Evaluation of Large Language Models in Recommendations for Depressive Disorders},
  school  = {University of Mannheim},
  year    = {2026},
  url     = {https://github.com/MaxSchikofski39/masterarbeit-llm-evaluation-public}
}
```

## License

* **Code (`05_pipeline/`, `06_ratings/rating_scripts/`):** Licensed under the [MIT License](LICENSE).
* **Data, Vignettes & Codebook (`01_earlyDocs/`, `02_vignettes/`, `03_criteria/`, `04_matrix/`, `06_ratings/`, `07_analysis/`):** Licensed under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).