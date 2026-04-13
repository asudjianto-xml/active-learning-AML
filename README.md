# Influence-Driven Active Learning for AML High-Risk Account Classification

A unified statistical framework connecting **influence functions**, **leverage**, **residuals**, **Cook's distance**, and **active learning** for anti-money laundering (AML) classification under severe class imbalance and limited labeled positives.

## Core Identity

> **Influence Function = Leverage x Residual.** Cook's distance is its squared norm. Active learning acquisition is its prospective evaluation on the unlabeled pool. These are not separate concepts — they are the same statistical object viewed from different points in time.

## Contents

| File | Description |
|---|---|
| `aml_active_learning_tutorial.ipynb` | Executable notebook with full implementation and visualizations |
| `aml_active_learning_tutorial_paper.docx` | Tutorial paper with theory, formulas, and code |
| `aml_influence_tutorial.docx` | Original reference tutorial document |
| `build_tutorial_docx.py` | Script to regenerate the tutorial paper |

## Framework Overview

### Statistical Diagnostics

| Concept | Formula | AML Role |
|---|---|---|
| **Leverage** h_ii | w_i x_i^T (X^T W X)^{-1} x_i | Unusual account profile (typology signal) |
| **Pearson Residual** r_i | (y_i - p_hat) / sqrt(p_hat(1-p_hat)) | Model underestimates risk |
| **Influence Function** | -(X^T W X)^{-1} x_i r_i | Parameter shift if labeled |
| **Cook's Distance** D_i | h_ii r_i^2 / [p(1-h_ii)^2] | Total influence = acquisition score |
| **Prospective Cook's D** | h_ii(unl) (1-p_hat)^2 / [p(1-h_ii)^2] | Active learning acquisition function |
| **PU Calibration** | P(y=1\|x) = P(s=1\|x) / c | Corrects for unlabeled != negative |

### Active Learning Loop

1. **Initialize** — Train on small labeled seed (200 accounts, ~5 confirmed positives)
2. **Score** — Apply model to unlabeled pool for predicted risk probabilities
3. **Acquire** — Rank by prospective Cook's distance with diversity-aware clustering
4. **Query oracle** — Submit top-k accounts to investigators for review
5. **Update** — Add labeled accounts to training set, retrain, repeat

### Acquisition Functions

- **Uncertainty sampling** — Selects where p_hat ~ 0.5 (leverage-based)
- **Prospective Cook's distance** — Leverage x residual^2 if labeled positive (the principled choice)
- **Query-by-Committee** — Ensemble disagreement as epistemic uncertainty proxy
- **Diversity-aware selection** — Clusters top candidates to maximize typology coverage

### Quadrant Analysis

|  | High Residual | Low Residual |
|---|---|---|
| **High Leverage** | **ACQUIRE FIRST** — unusual AND mispredicted | Monitor only — unusual but handled |
| **Low Leverage** | Feature-check — typical but mispredicted | Safe to defer — typical and handled |

## Synthetic Data

The notebook generates 10,000 accounts with 8 features and a 1% positive rate. Three laundering typologies are embedded with subtle distributional shifts:

- **Structuring** — Elevated near-CTR transaction counts, slightly higher velocity
- **Rapid movement** — Higher velocity, larger amounts, newer accounts, more cross-border activity
- **Shell company** — Fewer counterparties, larger amounts, high geographic risk, high cash ratio

Gaussian noise (30% of feature std) ensures realistic overlap between normal and suspicious populations.

### Features

| Feature | Description |
|---|---|
| `txn_velocity` | Transactions per day |
| `avg_txn_amount` | Average transaction amount ($K) |
| `counterparty_count` | Unique counterparties |
| `geographic_risk` | Weighted risk score of jurisdictions |
| `cash_ratio` | Fraction of cash transactions |
| `account_age_months` | Months since account opened |
| `cross_border_freq` | Cross-border transactions per month |
| `txn_count_near_ctr` | Transactions near CTR threshold ($10K) |

## Results

With 10 rounds of 30 queries each (300 total):

- **Prospective Cook's D** finds ~7x more positives than random sampling
- **AUC-PR improves** from ~0.47 to ~0.58 over the active learning loop
- **Multiple typologies** discovered across rounds (structuring, rapid movement, shell company)
- **PU learning** corrects the unlabeled-as-negative bias with estimated labeling probability c

## SR 11-7 Alignment

| Requirement | Framework Component |
|---|---|
| Conceptual soundness | Grounded in Cook (1977), Hampel (1974), Elkan & Noto (2008) |
| Outcome analysis | Hit rates per round, AUC-PR learning curves |
| Ongoing monitoring | Cook's distance on live data for concept drift detection |
| Data quality | Quadrant analysis flags data pipeline issues |
| Documentation | Reproducible acquisition scores, round-by-round audit tables |

## Requirements

```
numpy
pandas
scikit-learn
matplotlib
seaborn
```

## Usage

```bash
# Install dependencies
pip install numpy pandas scikit-learn matplotlib seaborn

# Run the notebook
jupyter notebook aml_active_learning_tutorial.ipynb

# Regenerate the tutorial paper
pip install python-docx
python build_tutorial_docx.py
```

## References

- Cook, R.D. (1977). Detection of influential observations in linear regression. *Technometrics*, 19(1), 15-18.
- Hampel, F.R. (1974). The influence curve and its role in robust estimation. *JASA*, 69(346), 383-393.
- Elkan, C. & Noto, K. (2008). Learning classifiers from only positive and unlabeled data. *KDD 2008*.
- Koh, P.W. & Liang, P. (2017). Understanding black-box predictions via influence functions. *ICML 2017*.
- Settles, B. (2009). Active learning literature survey. *CS Technical Report 1648*, UW-Madison.
- Board of Governors of the Federal Reserve System (2011). *SR 11-7: Guidance on model risk management*.
