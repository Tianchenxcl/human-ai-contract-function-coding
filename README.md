# A Human–AI Collaborative Multi-Agent System for Contractual Function Coding and Analysis in Construction Contracts

This repository accompanies the manuscript of the same title by Chenglong Xu, Yu Wang, Xueqing Zhang, and Fuhao Zu.

Contractual function coding under the control, coordination, and adaptation framework rarely achieves accuracy, efficiency, and interpretability simultaneously. Manual coding is slow and subjective, fine-tuned pre-trained language models (PLMs) plateau near 77% accuracy without verifiable rationales, and standalone large language models (LLMs) are unstable in fine-grained 11-class classification. This study distills a structured **Contract Function Codebook** from 14,222 manually coded contract sentences and develops a **human–AI collaborative multi-agent system** combining a temperature-scaled fine-tuned PLM (`DeBERTa-v3-base`), structured rule checking and dual-channel precedent retrieval with `DeepSeek-v4.1-flash-1017`, anti-bias expert review, and section-level comparative contract analysis.

This public release provides the source code, prompt templates, the frozen Contract Function Codebook, aggregate experimental results covering all empirical evaluations in the manuscript, figure-generation scripts, and all ten manuscript figures. **Confidential construction contract texts and sentence-level records are excluded; see [Data availability](#data-availability).**

## Start here

| Purpose | Entry point |
| --- | --- |
| Read the frozen Contract Function Codebook (66 subrules, 16 boundary rules) | [Contract_Function_Codebook.md](codebook/Contract_Function_Codebook.md) / [.docx](codebook/Contract_Function_Codebook.docx) |
| Inspect the four agent prompt templates | [prompts/](prompts/) |
| Inspect probability calibration and the 11×11 OOF confusion matrix | [results/codebook_and_calibration/](results/codebook_and_calibration/) |
| Inspect blind-test baseline, ablation, and sensitivity results (`N = 2,844`) | [table2_blind_test_and_ablations.csv](results/exp1_blind_test_ablations/table2_blind_test_and_ablations.csv) |
| Inspect four-expert counterbalanced crossover summaries | [results/exp2_expert_crossover/](results/exp2_expert_crossover/) |
| Inspect anonymized real construction contract profiles (`4` projects, `5,155` sentences) | [results/exp3_real_contracts/](results/exp3_real_contracts/) |
| Browse all ten manuscript figures and captions | [FIGURES.md](FIGURES.md) |
| Understand confidentiality restrictions and data-access requests | [Data availability](#data-availability) |

## System overview and workflow

### Dataset partitioning and domain knowledge construction

From 17 standard contracts (FIDIC, NEC, AIA, and JCT; 11,740 sentences) and 35 real construction contracts across 31 countries (8,872 sentences), deduplication yielded 17,778 unique contract sentences partitioned into a 14,222-sentence development set (80%) and a 3,556-sentence test set (20%, comprising 712 sentences for iterative system tuning and 2,844 held-out blind test sentences). Five-fold cross-validation on the development set produced out-of-fold (OOF) predictions used to fit temperature-scaling probability calibration (`T = 3.494`), construct the 11×11 historical confusion matrix, and populate the 14,222-sentence contract case database.

<img src="figures/fig1_data_and_knowledge_workflow.png" alt="Dataset construction and domain knowledge resources" width="820">

### Human–AI collaborative multi-agent architecture

<img src="figures/fig4_multi_agent_architecture.png" alt="Overall architecture of the human–AI collaborative multi-agent system" width="880">

| Component | Role in the multi-agent system |
| --- | --- |
| **Agent 1** (Model coding & preliminary judgment) | Runs fine-tuned `DeBERTa-v3-base` with OOF temperature scaling, performs Codebook rule checking with probabilities hidden to avoid confirmation bias, verifies verbatim text citations programmatically, and directly accepts only well-supported, high-confidence predictions while deferring uncertain sentences to Agent 2. |
| **Agent 2** (Case retrieval & handling category assignment) | Encodes deferred sentences with `all-mpnet-base-v2`, retrieves the top-5 semantically similar cases from the contract case database and up to 2 directional misclassification cases when a candidate pair exceeds the historical confusion threshold (`τ = 7.5%`), and assigns each sentence to **auto-acceptance**, **assisted expert review** (2–3 candidate labels plus traceable cues), or **independent expert coding** (model predictions and probabilities withheld to prevent anchoring bias). |
| **Expert review** | Domain experts review only deferred sentences in an offline blinded interface, confirming or revising assisted-review candidates and coding extreme-ambiguity units independently. |
| **Agent 3** (Comparative contractual function analysis) | Aggregates finalized sentence labels at the whole-contract and section levels and compares each real construction contract against its corresponding standard contract in the standard contract benchmark database to identify functional shifts and Particular Conditions risks. |

## Contract Function Codebook

The frozen [Contract Function Codebook](codebook/Contract_Function_Codebook.md) operationalizes the three contractual functions and 11 functional subclasses into **66 subrules** and **16 cross-category boundary rules** (`B01–B16`). Full structured inventory: [table1_codebook_rule_inventory.csv](results/codebook_and_calibration/table1_codebook_rule_inventory.csv).

| Contractual function | Functional subclass | Subrules | Key cross-category boundary rules |
| --- | --- | ---: | --- |
| **Coordination** | 0 Interpretations | 5 | B01, B15 |
| | 1 Task descriptions | 5 | B02, B03, B16 |
| | 2 Communication | 6 | B02, B08, B13 |
| | 3 Positional power | 6 | B04, B05, B09 |
| **Control** | 4 Rights entitlement | 6 | B04, B06, B12, B15 |
| | 5 Obligations | 11 | B03, B07, B10, B15, B16 |
| | 6 Penalties | 5 | B06, B07, B14, B16 |
| | 7 Behavior restrictions | 5 | B05 |
| | 8 Adjudication | 6 | B08, B09, B10 |
| **Adaptation** | 9 Environmental changes | 5 | B11, B12, B13, B14 |
| | 10 Task changes | 6 | B11, B12, B13 |
| **Total** | **11 functional subclasses** | **66** | **16 cross-category boundary rules** |

## Empirical results

### 1. Probability calibration and historical confusion patterns (Development set, `N = 14,222`)

Temperature scaling (`T = 3.494`) fitted strictly on development-set OOF logits reduced Expected Calibration Error (ECE) from `0.2281` to `0.0403` and Negative Log-Likelihood (NLL) from `2.3422` to `0.9250`, eliminating raw overconfidence where `84.09%` of sentences previously exceeded a `0.999` top-1 minus top-2 probability margin. The OOF confusion matrix identified 10 high-confusion directional pairs exceeding `τ = 7.5%` (details in [high_confusion_directional_pairs.csv](results/codebook_and_calibration/high_confusion_directional_pairs.csv)).

<img src="figures/fig2_calibration.png" alt="Probability calibration before and after temperature scaling" width="760">

<img src="figures/fig3_confusion_matrix_percentages.png" alt="Historical five-fold OOF confusion matrix" width="760">

### 2. Blind test benchmarks, module ablations, and threshold sensitivity (`N = 2,844`)

Full metrics and sanitized run summaries are provided in [results/exp1_blind_test_ablations/](results/exp1_blind_test_ablations/).

| System variant | Auto-acceptance coverage (%) | Auto-acceptance accuracy (%) | Auto-acceptance Cohen's Kappa (%) | Auto-accepted errors (`n`) | Error interception rate (%) | Assisted candidate hit / PLM-error hit (%) | Independent expert coding (%) |
| --- | ---: | ---: | ---: | ---: | ---: | :---: | ---: |
| **B1**: Fine-tuned PLM (`DeBERTa-v3-base`) | 100.00 | 77.04 | 72.34 | 653 | 0.00 | - | 0.00 |
| **B2**: Direct LLM coding (with Codebook) | 100.00 | 58.54 | 51.55 | 1,179 | 0.00 | - | 0.00 |
| **B3**: Same-coverage probability threshold | 45.39 | 87.84 | 80.84 | 157 | 75.96 | - | 0.00 |
| **Multi-Agent System (`τ = 7.5%`)** | **45.39** | **92.02** | **89.70** | **103** | **84.23** | **91.67 / 76.06** | **2.25** |
| **A1**: w/o probability calibration | 53.06 | 89.07 | 86.47 | 165 | 74.73 | 91.65 / 76.74 | 1.90 |
| **A2**: w/o Codebook | 51.34 | 88.08 | 85.22 | 174 | 73.35 | 88.38 / 66.32 | 0.25 |
| **A3**: w/o historical confusion & directional error retrieval | 48.38 | 90.70 | 88.26 | 128 | 80.40 | 91.70 / 76.52 | 2.50 |
| **A4**: w/o top-5 similar cases | 46.31 | 91.12 | 88.75 | 117 | 82.08 | 85.74 / 68.52 | 9.07 |
| **S1**: Threshold `τ = 10.0%` | 46.34 | 91.81 | 89.52 | 108 | 83.46 | 91.52 / 75.83 | 2.22 |

Programmatic verification confirmed 100% traceability of cited Codebook rule IDs and verbatim sentence spans across all 2,844 blind test sentences.

<img src="figures/fig5_ablations.png" alt="Auto-acceptance accuracy and error interception rate across baselines and ablations" width="760">

### 3. Four-expert counterbalanced crossover experiment (`260` unique sentences, `920` observations)

Four domain experts completed paired manual coding and human–AI collaborative review sessions under opposite AB/BA condition orders. Full aggregate tables are archived in [results/exp2_expert_crossover/](results/exp2_expert_crossover/).

**End-to-end performance weighted to all `N = 2,844` blind test sentences (Table 4):**

| Condition | Sample size (`n`) | Accuracy (%) | Cohen's Kappa (%) | Mean time (s) | Total expert time (h) |
| --- | ---: | ---: | ---: | ---: | ---: |
| Fine-tuned PLM | 2,844 | 77.04 | 72.34 | 0.00 | 0.00 |
| Manual coding (single expert) | 2,844 | 90.72 | 88.86 | 39.20 | 30.97 |
| **Human–AI collaboration** | **2,844** | **94.70** | **93.62** | **17.28** | **13.65** |

**Performance by handling category (Table 5) and automation-bias check (Table 6):**

| Handling category and coding mode | Observations (`n`) | Accuracy (%) | Cohen's Kappa (%) | Mean time ± SD (s) | Median [IQR] (s) |
| --- | ---: | ---: | ---: | ---: | ---: |
| Auto-acceptance: Manual coding | 120 | 97.50 | 96.77 | 35.47 ± 12.00 | 32.81 [29.0, 38.9] |
| Assisted expert review: Manual coding | 320 | 85.63 | 83.37 | 42.43 ± 12.18 | 40.17 [34.6, 46.4] |
| **Assisted expert review: Human–AI collaboration** | **320** | **97.81** | **97.46** | **31.41 ± 6.11** | **29.75 [27.2, 34.3]** |
| Independent expert coding: Manual coding | 80 | 72.50 | 63.49 | 39.23 ± 9.01 | 39.02 [32.7, 45.2] |
| **Independent expert coding: Human–AI collaboration** | **80** | **76.25** | **67.70** | **37.18 ± 8.52** | **36.25 [30.7, 41.8]** |

- **Inter-expert agreement**: Cohen's Kappa on shared sentences increased from `74.38%` to `89.43%` (`+15.05 pp`) for Experts 1 & 3 and from `71.63%` to `86.95%` (`+15.32 pp`) for Experts 2 & 4.
- **Automation-bias evaluation**: Under assisted expert review, candidate-hit sentences (`n = 292`) achieved `99.66%` accuracy (`+11.64 pp` vs. manual coding, zero errant overrides). Candidate-miss sentences (`n = 28`) achieved `78.57%` independent correction accuracy (`+17.86 pp` vs. manual coding), leaving `21.43%` residual automation bias within misses (`1.88%` of all 320 assisted judgments).

<img src="figures/fig6_end_to_end_accuracy_time.png" alt="End-to-end accuracy and expert coding time" width="720">

<img src="figures/fig7_handling_mode_comparison.png" alt="Accuracy and coding time across handling categories" width="740">

<img src="figures/fig8_agreement_correlation_bias.png" alt="Inter-expert agreement, length-time correlation, and automation-bias evaluation" width="840">

### 4. Real construction contract generalization and comparative analysis (`4` projects, `5,155` sentences)

Four previously unseen real international construction contracts spanning three contracting modes (DBB, DB, EPC) and two FIDIC editions (1999 and 2017) were coded end-to-end and benchmarked against their corresponding FIDIC standard contracts. Anonymized section-level profiles (without contract text) are archived in [results/exp3_real_contracts/](results/exp3_real_contracts/).

| Case | Project background | Contracting mode & standard contract | Sentences (modified/added) | Auto / Assisted / Independent (%) | Assisted candidate hit (%) | Coordination / Control / Adaptation shift vs. standard (Δpp) |
| --- | --- | --- | ---: | :---: | ---: | :---: |
| **Case 1** | Qatar port project | DBB (FIDIC 1999 Red Book) | 985 (36.95%) | 53.91 / 44.67 / 1.42 | 93.41 | −8.84 / +10.51 / −1.67 |
| **Case 2** | Sri Lanka port and municipal project | DB (FIDIC 1999 Yellow Book) | 1,110 (48.47%) | 51.80 / 46.58 / 1.62 | 92.07 | −2.86 / +6.74 / −3.88 |
| **Case 3** | International project-financed power plant | EPC (FIDIC 1999 Silver Book) | 1,190 (46.13%) | 50.00 / 46.39 / 3.61 | 92.03 | +2.11 / −0.30 / −1.81 |
| **Case 4** | Peru transport infrastructure project | DBB (FIDIC 2017 Red Book) | 1,870 (47.65%) | 44.55 / 52.62 / 2.83 | 91.97 | −4.54 / +5.32 / −0.78 |

<img src="figures/fig9_cross_case_function_shifts.png" alt="Contractual function shifts across four real construction contracts" width="880">

<img src="figures/fig10_section_profiles_case1_case3.png" alt="Section-level contractual function profiles for Case 1 and Case 3" width="840">

## Repository structure

```text
codebook/
  Contract_Function_Codebook.docx            Frozen Codebook (Word format)
  Contract_Function_Codebook.md              Frozen Codebook (Markdown view)
prompts/
  01_rule_check.md                           Agent 1 Call 1: Codebook rule verification
  02_preliminary_decision.md                 Agent 1 Call 2: Preliminary handling judgment
  03_retrieval_decision.md                   Agent 2: Precedent-assisted decision
  04_contract_function_report.md             Agent 3: Whole-contract comparative analysis
code/
  routing_inputs.py                          OOF temperature scaling, confusion matrix, and loaders
  deepseek_triage.py                         LLM client and strict citation/schema validator
  case_retrieval.py                          Dual-channel MPNet and directional-error retrieval
  run_triage.py                              CLI runner for multi-agent coding
  run_ablation.py                            Baseline, ablation, and threshold sensitivity runner
  contract_io.py                             Contract parsing and DeBERTa inference utilities
  export_excel_reports.py                    Blinded expert review workbook exporter
  agent3_reporting.py                        Whole-contract and section-level comparative analysis
  real_contract_pipeline.py                  End-to-end pipeline for real construction contracts
  plotting/                                  Scripts reproducing Figures 2, 3, and 5–10
notebooks/
  01_development_oof_and_case_database_prep.ipynb
  02_test_set_feature_and_embedding_prep.ipynb
  03_multi_agent_blind_test_experiment.ipynb
  04_baseline_and_ablation_experiments.ipynb
  05_real_contract_end_to_end_pipeline.ipynb
results/
  codebook_and_calibration/                  Table 1, OOF calibration bands, 11x11 confusion matrix
  exp1_blind_test_ablations/                 Table 2, blind-test strata, sanitized summary JSONs
  exp2_expert_crossover/                     Tables 3–6, agreement/correlation summaries, manifest
  exp3_real_contracts/                       Tables 7–9, anonymized section-level profiles (Cases 1–4)
figures/                                     Manuscript Figures 1–10 (600 DPI plots & diagrams)
FIGURES.md                                   Figure-by-figure guide and source mapping
LICENSE                                      Non-Commercial Academic Research License
requirements.txt                             Python dependencies
```

*Terminology compatibility note:* Historical module names, script filenames, and machine-readable JSON keys containing `routing` or `triage` are retained for compatibility with the original experimental codebase. Throughout the manuscript and this documentation, the corresponding mechanism is described as **handling category assignment** across **auto-acceptance**, **assisted expert review**, and **independent expert coding**. Similarly, internal ablation folder identifiers `a4_no_history` and `a5_no_similar_cases` correspond to **A3** and **A4** in manuscript Table 2.

## Reproducing figures and running the code

### Reproduce manuscript plots (no private contract data required)

Install the lightweight plotting dependencies in Python 3.10+:

```bash
pip install -r requirements.txt
```

Regenerate the quantitative manuscript figures into a local directory (for example, `reproduced_figures/`):

```bash
python code/plotting/plot_fig2_fig5_calibration_and_ablations.py --output-dir reproduced_figures
python code/plotting/plot_fig3_confusion_matrices.py results/codebook_and_calibration/oof_historical_confusion_matrix.xlsx --output-dir reproduced_figures
python code/plotting/plot_fig6_end_to_end_accuracy_time.py --output-dir reproduced_figures
python code/plotting/plot_fig7_handling_mode_comparison.py --output-dir reproduced_figures
python code/plotting/plot_fig8_agreement_correlation_bias.py --output-dir reproduced_figures
python code/plotting/plot_fig9_cross_case_function_shifts.py --output-dir reproduced_figures
python code/plotting/plot_fig10_section_profiles_case1_case3.py --output-dir reproduced_figures
```

### Running the multi-agent pipeline on authorized contract data

Running `code/run_triage.py`, `code/run_ablation.py`, or `code/real_contract_pipeline.py` requires an authorized contract corpus, a fine-tuned `DeBERTa-v3-base` checkpoint, `all-mpnet-base-v2` embeddings, and an OpenAI-compatible DeepSeek API endpoint configured via environment variables:

```bash
export DEEPSEEK_API_KEY="your_api_key"
export DEEPSEEK_ENDPOINT="https://api.deepseek.com/v1/chat/completions"
export DEEPSEEK_MODEL="deepseek-v4.1-flash"
```

Pass `--help` to any CLI script (e.g., `python code/run_triage.py --help`) to view all path and hyperparameter options.

## Data availability

This repository publicly releases all source code, prompt templates, the frozen Contract Function Codebook, the five-fold OOF confusion matrix, probability calibration statistics, aggregate blind-test and ablation results, four-expert crossover summary statistics, anonymized section-level profiles for the four real construction contracts, plotting scripts, and manuscript Figures 1–10.

**Because the underlying construction contracts are subject to confidentiality restrictions, raw contract texts, sentence-level annotations, contract case database records, expert review workbooks containing clause text, fine-tuned model weights, and sentence-level API logs cannot be made publicly available.**

Researchers who wish to obtain access to the contract data for academic research purposes may contact the corresponding author/maintainer at **cxucg@connect.ust.hk** to request research permission.

## License

All released code, prompt templates, the frozen Contract Function Codebook, aggregate results, and figures are released under the [Non-Commercial Academic Research License](LICENSE) (consistent with CC BY-NC 4.0 for non-code materials):

- **Academic and non-commercial research use:** Free to use, adapt, and cite for academic and non-commercial research purposes with proper attribution to the accompanying manuscript.
- **Commercial use:** Any commercial use or deployment requires prior written authorization from the authors. Please contact **cxucg@connect.ust.hk** for commercial licensing inquiries.

## Citation and contact

Manuscript title: *A Human–AI Collaborative Multi-Agent System for Contractual Function Coding and Analysis in Construction Contracts*  
Authors: Chenglong Xu, Yu Wang, Xueqing Zhang, Fuhao Zu

Full bibliographic details will be added upon publication. For questions regarding the code, Codebook, or research data access, please contact **cxucg@connect.ust.hk**.
