"""
Build the AML Active Learning tutorial paper as a .docx file.
Consistent with the implemented notebook code.
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import docx.oxml.ns as ns

doc = Document()

# --- Styles ---
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)
style.paragraph_format.space_after = Pt(6)

for level in range(1, 4):
    hstyle = doc.styles[f'Heading {level}']
    hstyle.font.name = 'Calibri'
    hstyle.font.color.rgb = RGBColor(0x1A, 0x3C, 0x6E)

# --- Helper ---
def add_code(doc, code_text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(code_text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x20, 0x20, 0x20)

def add_key_insight(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = RGBColor(0x8B, 0x00, 0x00)

def add_table_row(table, cells_text, bold=False):
    row = table.add_row()
    for i, text in enumerate(cells_text):
        cell = row.cells[i]
        cell.text = text
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(9)
                run.font.name = 'Calibri'
                if bold:
                    run.bold = True

# =========================================================================
# TITLE
# =========================================================================
title = doc.add_heading('', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('Influence Functions, Leverage, Residuals & Active Learning\nfor AML High-Risk Account Classification')
run.font.size = Pt(20)
run.font.color.rgb = RGBColor(0x1A, 0x3C, 0x6E)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('TUTORIAL & IMPLEMENTATION GUIDE')
run.font.size = Pt(12)
run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
run.bold = True

# Scope box
scope_table = doc.add_table(rows=1, cols=1)
scope_table.alignment = WD_TABLE_ALIGNMENT.CENTER
cell = scope_table.rows[0].cells[0]
cell.text = (
    "Scope: This tutorial develops a unified statistical framework connecting influence functions, "
    "leverage, Pearson residuals, Cook's distance, and active learning — with direct application to "
    "anti-money laundering (AML) classification under severe class imbalance and limited labeled positives.\n\n"
    "Audience: Data scientists and model risk practitioners with working knowledge of logistic regression and scikit-learn.\n\n"
    "Companion notebook: aml_active_learning_tutorial.ipynb"
)

# =========================================================================
# 1. THE AML CLASSIFICATION PROBLEM
# =========================================================================
doc.add_heading('1. The AML Classification Problem', level=1)

doc.add_paragraph(
    'Anti-money laundering (AML) models face one of the most difficult classification environments '
    'in applied machine learning: severe class imbalance (often 0.01\u20131% positive rate), lagged and '
    'noisy labels, evolving typologies, and strict regulatory oversight under SR 11-7 and OCC 2011-12. '
    'The central challenge is not simply model accuracy \u2014 it is knowing which unlabeled accounts are '
    'most worth investigating given scarce investigator bandwidth.'
)

doc.add_heading('1.1 Why Standard Approaches Fall Short', level=2)

doc.add_paragraph(
    'Random sampling of the unclassified population wastes investigator effort on accounts that '
    'contribute little information to the model. Over-sampling (SMOTE, ADASYN) to 1:1 balance inflates '
    'recall at the cost of precision, generating alert fatigue. What is needed is a principled, '
    'statistically justified strategy for identifying the accounts in the unlabeled pool that are most '
    'likely to be true positives \u2014 and whose labeling would most improve the model.'
)

doc.add_heading('1.2 The Unified Framework', level=2)

doc.add_paragraph(
    'The framework developed in this tutorial connects four classical statistical diagnostics to the '
    'active learning pipeline:'
)

add_key_insight(doc,
    'Key Insight: Active learning acquisition functions are prospective influence analysis. '
    'Influence functions, Cook\u2019s distance, and leverage are retrospective influence analysis on training data. '
    'They are the same mathematical object evaluated at different points in time.'
)

# Summary table
t = doc.add_table(rows=1, cols=4)
t.style = 'Table Grid'
headers = ['Statistical Concept', 'Role in Model', 'Active Learning Analog', 'AML Interpretation']
for i, h in enumerate(headers):
    t.rows[0].cells[i].text = h
    for p in t.rows[0].cells[i].paragraphs:
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(9)

rows_data = [
    ['Leverage h_ii', 'Distance of x_i from feature centroid', 'Uncertainty sampling', 'Unusual account profile (typology signal)'],
    ['Pearson Residual r_i', 'Standardized prediction error', 'Expected error if labeled positive', 'Model underestimates risk'],
    ['Influence Function IF(z_i)', 'Parameter shift if z_i is upweighted', 'Expected parameter shift if labeled', 'How much would this account reshape the model?'],
    ["Cook's Distance D_i", 'Total influence = h_ii \u00d7 r_i\u00b2', 'Acquisition score', 'Most valuable account to investigate'],
]
for row_data in rows_data:
    add_table_row(t, row_data)

# =========================================================================
# 2. LEVERAGE
# =========================================================================
doc.add_heading('2. Leverage', level=1)

doc.add_heading('2.1 Definition', level=2)

doc.add_paragraph(
    'For a generalized linear model (GLM) fitted on design matrix X \u2208 \u211d\u207f\u02e3\u1d56 '
    'with weight matrix W = diag(p\u0302_i(1\u2212p\u0302_i)), the hat matrix is:'
)

# Formula table
ft = doc.add_table(rows=1, cols=1)
ft.style = 'Table Grid'
ft.rows[0].cells[0].text = (
    'H = W^{1/2} X (X\u1d40WX)^{-1} X\u1d40 W^{1/2}\n\n'
    'h_ii = w_i x_i\u1d40 (X\u1d40WX)^{-1} x_i'
)

doc.add_paragraph(
    'The diagonal entry h_ii \u2208 [0,1] is the self-leverage of observation i. It measures the '
    'Mahalanobis distance of x_i from the centroid of the training data in the weighted feature space. '
    'Observations with large h_ii lie far from the data mass and therefore exert disproportionate '
    'influence on the fitted hyperplane.'
)

doc.add_heading('2.2 Properties', level=2)

doc.add_paragraph(
    'Range: 1/n \u2264 h_ii \u2264 1. Sum: \u03a3h_ii = p (number of parameters).\n'
    'High leverage rule of thumb: Flag observations where h_ii > 2p/n.\n'
    'Variance of fitted value: Var(p\u0302_i) \u221d h_ii. High leverage = high prediction variance = high uncertainty.\n'
    'AML meaning: An account with unusual transaction velocity, counterparty network structure, or '
    'geographic exposure will have high leverage \u2014 it is an outlier in feature space, which is itself a typology signal.'
)

doc.add_heading('2.3 Implementation', level=2)

add_code(doc,
'''def compute_leverage(X, model):
    """Diagonal of the GLM hat matrix for logistic regression."""
    p_hat = model.predict_proba(X)[:, 1]
    w = p_hat * (1 - p_hat)  # GLM weights
    XtWX = (X.T * w) @ X    # p x p
    XtWX_inv = np.linalg.pinv(XtWX)
    leverage = np.array([
        w[i] * X[i] @ XtWX_inv @ X[i]
        for i in range(len(X))
    ])
    return leverage'''
)

# =========================================================================
# 3. RESIDUALS
# =========================================================================
doc.add_heading('3. Residuals', level=1)

doc.add_heading('3.1 Response Residual', level=2)
doc.add_paragraph(
    'The response residual is the raw prediction error: r_i = y_i \u2212 p\u0302_i. '
    'For a high-risk account (y_i=1) predicted with low probability, r_i \u2248 1. '
    'This is the account the model most severely underestimates.'
)

doc.add_heading('3.2 Pearson Residual', level=2)
doc.add_paragraph('The Pearson residual standardizes by the binomial variance:')

ft2 = doc.add_table(rows=1, cols=1)
ft2.style = 'Table Grid'
ft2.rows[0].cells[0].text = 'r_i(Pearson) = (y_i \u2212 p\u0302_i) / \u221a(p\u0302_i(1\u2212p\u0302_i))'

doc.add_paragraph(
    'Pearson residuals are approximately N(0,1) under correct specification. Values |r_i| > 2 indicate '
    'poorly fitted observations. In AML, a confirmed high-risk account with a low predicted score will '
    'always have a large Pearson residual \u2014 it is a case the model fails to explain.'
)

doc.add_heading('3.3 Deviance Residual', level=2)
doc.add_paragraph('The deviance residual is the signed square root of the contribution to the log-likelihood ratio statistic:')

ft3 = doc.add_table(rows=1, cols=1)
ft3.style = 'Table Grid'
ft3.rows[0].cells[0].text = 'd_i = sign(y_i \u2212 p\u0302_i) \u00d7 \u221a(2[y_i log(y_i/p\u0302_i) + (1\u2212y_i)log((1\u2212y_i)/(1\u2212p\u0302_i))])'

doc.add_paragraph(
    'Deviance residuals are preferred for model diagnostics because they are more symmetric and better '
    'approximated by a normal distribution than Pearson residuals in the tails.'
)

doc.add_heading('3.4 Implementation', level=2)

add_code(doc,
'''def compute_residuals(X, y, model):
    """Compute response, Pearson, and deviance residuals."""
    p_hat = model.predict_proba(X)[:, 1]
    eps = 1e-8
    r_response = y - p_hat
    r_pearson = r_response / np.sqrt(p_hat * (1 - p_hat) + eps)
    dev = 2 * (y * np.log((y + eps) / (p_hat + eps))
             + (1 - y) * np.log((1 - y + eps) / (1 - p_hat + eps)))
    r_deviance = np.sign(r_response) * np.sqrt(np.abs(dev))
    return r_response, r_pearson, r_deviance'''
)

# =========================================================================
# 4. THE INFLUENCE FUNCTION
# =========================================================================
doc.add_heading('4. The Influence Function', level=1)

doc.add_heading('4.1 Definition', level=2)
doc.add_paragraph(
    'The influence function (Hampel 1974; Koh & Liang 2017) measures how the model parameters \u03b8 '
    'change when training point z_i = (x_i, y_i) is upweighted by an infinitesimal \u03b5:'
)

ft4 = doc.add_table(rows=1, cols=1)
ft4.style = 'Table Grid'
ft4.rows[0].cells[0].text = (
    'IF(z_i) = d\u03b8_\u03b5/d\u03b5 |_{\u03b5=0}\n\n'
    '       = \u2212H_\u03b8^{-1} \u2207_\u03b8 L(z_i, \u03b8)\n\n'
    '       = \u2212(X\u1d40WX)^{-1} x_i r_i'
)

doc.add_paragraph(
    'The last line holds exactly for logistic regression. The influence function is a vector in parameter '
    'space of length p describing the direction and magnitude of the parameter shift induced by observation i.'
)

doc.add_heading('4.2 The Factored Form: IF = Leverage \u00d7 Residual', level=2)

ft5 = doc.add_table(rows=1, cols=1)
ft5.style = 'Table Grid'
ft5.rows[0].cells[0].text = 'Core Identity:  IF(z_i) = \u2212(X\u1d40WX)^{-1} x_i \u00b7 r_i    =    [leverage matrix component] \u00d7 [residual]'

doc.add_paragraph(
    'This factorization is exact for GLMs and a first-order approximation for tree ensembles and neural networks. '
    'It reveals that there are exactly two independent sources of influence:\n\n'
    'Leverage component: (X\u1d40WX)^{-1}x_i \u2014 how far observation i is from the data centroid in feature space. '
    'This is determined entirely by X, not by y.\n\n'
    'Residual: r_i \u2014 how wrong the model is at observation i. This is determined by y and the current model fit.\n\n'
    'An observation can be influential by being unusual in feature space (high leverage), by being poorly predicted '
    '(large residual), or both. In AML, the most dangerous missed cases are accounts that are unusual AND poorly predicted.'
)

doc.add_heading('4.3 Influence on Predictions', level=2)
doc.add_paragraph('The scalar influence of observation i on the prediction at j is:')

ft6 = doc.add_table(rows=1, cols=1)
ft6.style = 'Table Grid'
ft6.rows[0].cells[0].text = (
    'IF(z_i \u2192 x_j) = h_ij \u00b7 r_i / (1 \u2212 h_ii)\n\n'
    'where h_ij = w_i x_j\u1d40 (X\u1d40WX)^{-1} x_i  (cross-leverage)'
)

doc.add_paragraph(
    'When i = j this gives the self-influence: the prediction at x_i is disproportionately pulled '
    'toward y_i by a factor of (1\u2212h_ii)^{-1}. High-leverage observations are therefore doubly '
    'dangerous: they are influential AND their influence is amplified.'
)

doc.add_heading('4.4 Implementation', level=2)

add_code(doc,
'''class InfluenceFunction:
    """Influence function computations for logistic regression."""

    def __init__(self, model, X, y, damping=1e-2):
        self.model = model
        self.X, self.y = X, y
        self.n, self.p = X.shape
        p_hat = model.predict_proba(X)[:, 1]
        self.p_hat = p_hat
        w = p_hat * (1 - p_hat)
        self.w = w
        XtWX = (X.T * w) @ X + damping * np.eye(X.shape[1])
        self.H_inv = np.linalg.inv(XtWX)
        self.r = y - p_hat

    def IF_params(self, i):
        """Parameter-space influence vector of observation i."""
        return -self.H_inv @ self.X[i] * self.r[i]

    def IF_norm(self, i):
        """Scalar summary: ||IF(i)||^2 ~ h_ii * r_i^2."""
        h_ii = self.w[i] * self.X[i] @ self.H_inv @ self.X[i]
        return h_ii * self.r[i] ** 2

    def IF_prediction(self, i, j):
        """Scalar influence of observation i on prediction at j."""
        h_ij = self.w[i] * self.X[j] @ self.H_inv @ self.X[i]
        h_ii = self.w[i] * self.X[i] @ self.H_inv @ self.X[i]
        return h_ij * self.r[i] / (1 - h_ii + 1e-8)'''
)

# =========================================================================
# 5. COOK'S DISTANCE AND DFFITS
# =========================================================================
doc.add_heading("5. Cook's Distance and DFFITS", level=1)

doc.add_heading("5.1 Cook's Distance", level=2)
doc.add_paragraph(
    "Cook's distance summarizes the total influence of observation i on all fitted values when i is "
    "deleted from the training set:"
)

ft7 = doc.add_table(rows=1, cols=1)
ft7.style = 'Table Grid'
ft7.rows[0].cells[0].text = (
    'D_i = (y\u0302 \u2212 y\u0302_(-i))\u1d40 (X\u1d40WX) (y\u0302 \u2212 y\u0302_(-i)) / p\n\n'
    '   = h_ii \u00b7 r_i(Pearson)\u00b2 / [p \u00b7 (1 \u2212 h_ii)\u00b2]'
)

doc.add_paragraph(
    "The second line exposes the leverage \u00d7 residual\u00b2 structure directly. Cook's distance is the "
    "squared L2 norm of the influence function, scaled by p. The (1\u2212h_ii)\u00b2 in the denominator "
    "creates super-linear amplification for high-leverage points: doubling leverage more than doubles Cook's D."
)

add_key_insight(doc,
    "Theorem: Cook's D_i = ||IF(z_i)||\u00b2 / (p \u00b7 \u03c3\u00b2). Cook's distance is the squared norm "
    "of the influence function. They are the same object at different levels of aggregation."
)

doc.add_heading('5.2 DFFITS', level=2)
doc.add_paragraph('DFFITS measures the standardized change in the fitted value at i when i is deleted:')

ft8 = doc.add_table(rows=1, cols=1)
ft8.style = 'Table Grid'
ft8.rows[0].cells[0].text = 'DFFITS_i = r_i(Pearson) \u00d7 \u221a(h_ii / (1 \u2212 h_ii))'

doc.add_paragraph(
    "DFFITS is the square root of Cook's D (up to scaling). It is signed, so it indicates the direction "
    "of influence. Flag when |DFFITS| > 2\u221a(p/n)."
)

doc.add_heading('5.3 Implementation', level=2)

add_code(doc,
'''def compute_cooks_distance(leverage, pearson_residuals, p):
    """Cook's distance: h_ii * r_pearson^2 / (p * (1 - h_ii)^2)"""
    return (leverage * pearson_residuals**2) / (p * (1 - leverage + 1e-8)**2)

def compute_dffits(leverage, pearson_residuals):
    """DFFITS: r_pearson * sqrt(h_ii / (1 - h_ii))"""
    return pearson_residuals * np.sqrt(leverage / (1 - leverage + 1e-8))'''
)

doc.add_heading('5.4 The Complete Identity Chain', level=2)

add_code(doc,
'''                LEVERAGE h_ii          RESIDUAL r_i
                (X-outlier)            (y-outlier)
                     |                      |
                     +----------+-----------+
                                |
              IF_scalar(i)  =  h_ii  x  r_i^2
                                |
          +---------------------+---------------------+
          |                     |                     |
     Cook's D               DFFITS            Active Learning
   h_ii r_i^2           r_i sqrt(h_ii/        Acquisition Score
 ──────────────        (1-h_ii))        E[h_ii * r_i^2 | labeled]
 p (1-h_ii)^2

  [deletion]       [prediction shift]   [prospective - unlabeled]'''
)

# =========================================================================
# 6. ACTIVE LEARNING FOR AML SAMPLE ACQUISITION
# =========================================================================
doc.add_heading('6. Active Learning for AML Sample Acquisition', level=1)

doc.add_paragraph(
    'Active learning is the process of iteratively selecting the most informative unlabeled samples '
    'for labeling (investigator review) in order to maximally improve the model with the fewest queries. '
    'In AML, each query corresponds to a referral to a financial investigator \u2014 a scarce and expensive '
    'resource. The framework developed in the previous sections provides the rigorous statistical '
    'foundation for this selection.'
)

add_key_insight(doc,
    'Connection: Active learning acquisition = prospective Cook\'s distance on the unlabeled pool. '
    'For each unlabeled account, ask: if this were labeled positive, how much would it shift the model? '
    'The answer is the influence function evaluated prospectively.'
)

doc.add_heading('6.1 The Active Learning Loop', level=2)
doc.add_paragraph(
    'The canonical active learning loop consists of five steps repeated until the labeling budget is '
    'exhausted or performance converges:\n\n'
    '1. Initialize. Train an initial model on a small labeled seed set (e.g. 200 accounts with ~5 confirmed positives).\n\n'
    '2. Score unlabeled pool. Apply the current model to all unclassified accounts to obtain predicted risk probabilities.\n\n'
    '3. Compute acquisition scores. Apply an acquisition function to rank unlabeled accounts by their expected value to the model.\n\n'
    '4. Query oracle. Submit top-k accounts to investigators for review. Investigators return binary labels (high-risk / not high-risk).\n\n'
    '5. Update. Add newly labeled accounts to the training set, retrain the model, and return to step 2.'
)

doc.add_heading('6.2 Acquisition Functions', level=2)

doc.add_heading('6.2.1 Uncertainty Sampling (Leverage-Based)', level=3)
doc.add_paragraph(
    'Selects accounts where the model is most uncertain \u2014 equivalent to selecting high-leverage '
    'points in the unlabeled pool:'
)

add_code(doc,
'''def uncertainty_acquisition(model, X_unlabeled):
    """Select accounts where model is most uncertain (p near 0.5)."""
    probs = model.predict_proba(X_unlabeled)[:, 1]
    return 1 - np.abs(2 * probs - 1)'''
)

doc.add_heading("6.2.2 Prospective Cook's Distance (Leverage \u00d7 Residual)", level=3)
doc.add_paragraph(
    "The principled acquisition function: for each unlabeled account, compute the Cook's distance it "
    "would have if labeled positive. This jointly captures leverage (unusual feature profile) and "
    "residual (model confidence that it is negative):"
)

add_code(doc,
'''def prospective_cooks_acquisition(model, X_train, y_train, X_unlabeled):
    """
    Prospective Cook's D for unlabeled accounts.
    IF labeled positive, how much would each account shift the model?
    """
    p_hat = model.predict_proba(X_train)[:, 1]
    w_train = p_hat * (1 - p_hat)
    XtWX = (X_train.T * w_train) @ X_train
    XtWX_inv = np.linalg.pinv(XtWX)
    p_params = X_train.shape[1]

    p_unl = model.predict_proba(X_unlabeled)[:, 1]
    w_unl = p_unl * (1 - p_unl)

    h_unl = np.array([
        w_unl[i] * X_unlabeled[i] @ XtWX_inv @ X_unlabeled[i]
        for i in range(len(X_unlabeled))
    ])
    r_prospective = 1 - p_unl
    return (h_unl / p_params) * (r_prospective**2 / (1 - h_unl + 1e-8)**2)'''
)

doc.add_heading('6.2.3 Query-by-Committee (Ensemble Disagreement)', level=3)
doc.add_paragraph(
    'Train an ensemble of models on bootstrap samples. Accounts where committee members strongly disagree '
    'have high epistemic uncertainty and correspond to high-leverage regions of feature space:'
)

add_code(doc,
'''class CommitteeAcquisition:
    def __init__(self, n_members=10):
        self.models = [
            RandomForestClassifier(
                n_estimators=50, class_weight='balanced', random_state=i
            ) for i in range(n_members)
        ]

    def fit(self, X, y):
        n = len(X)
        for m in self.models:
            idx = np.random.choice(n, n, replace=True)
            m.fit(X[idx], y[idx])
        return self

    def acquisition_score(self, X_unlabeled):
        probs = np.array([m.predict_proba(X_unlabeled)[:, 1]
                          for m in self.models])
        mean_p = probs.mean(axis=0)
        variance = probs.var(axis=0)
        return 0.6 * mean_p + 0.4 * variance'''
)

doc.add_heading('6.2.4 Diversity-Aware Acquisition', level=3)
doc.add_paragraph(
    "High-Cook's-D accounts often cluster in the same typology. Diversity-aware acquisition prevents "
    "querying redundant accounts from the same cluster:"
)

add_code(doc,
'''def diverse_acquisition(X_unlabeled, scores, n_query=30):
    """
    Cluster top candidates, then select the highest-scoring
    account from each cluster -- maximizing typology coverage.
    """
    n_candidates = min(n_query * 3, len(X_unlabeled))
    candidates = np.argsort(scores)[-(n_candidates):]
    X_cand = StandardScaler().fit_transform(X_unlabeled[candidates])
    s_cand = scores[candidates]

    n_clusters = min(n_query, len(candidates))
    labels = MiniBatchKMeans(
        n_clusters=n_clusters, random_state=42, n_init=3
    ).fit_predict(X_cand)

    selected = []
    for k in range(n_clusters):
        mask = labels == k
        if mask.sum() == 0:
            continue
        best = candidates[mask][np.argmax(s_cand[mask])]
        selected.append(best)
    return np.array(selected)'''
)

# =========================================================================
# 6.3 PU LEARNING
# =========================================================================
doc.add_heading('6.3 Positive-Unlabeled (PU) Learning', level=2)

doc.add_paragraph(
    'Standard supervised learning misspecifies the AML problem. The unclassified pool contains '
    'unlabeled accounts \u2014 not confirmed negatives. Treating them as negatives biases the model. '
    'PU learning (Elkan & Noto 2008) corrects this by estimating the probability c = P(labeled | truly positive) '
    'and calibrating predicted scores accordingly:'
)

ft9 = doc.add_table(rows=1, cols=1)
ft9.style = 'Table Grid'
ft9.rows[0].cells[0].text = 'P(y=1 | x) = P(s=1 | x) / c\n\nwhere c = P(s=1 | y=1) estimated from held-out unlabeled scores'

add_code(doc,
'''class PUBaggingClassifier:
    """PU Learning via bagging (Elkan & Noto 2008)."""
    def __init__(self, n_estimators=50):
        self.n_estimators = n_estimators
        self.estimators_ = []
        self.c_ = None

    def fit(self, X_pos, X_unlabeled):
        n_pos = len(X_pos)
        held_scores = []
        self.estimators_ = []
        for i in range(self.n_estimators):
            rng_i = np.random.default_rng(i)
            idx = rng_i.choice(len(X_unlabeled), size=n_pos, replace=False)
            held = np.setdiff1d(np.arange(len(X_unlabeled)), idx)
            X_tr = np.vstack([X_pos, X_unlabeled[idx]])
            y_tr = np.array([1]*n_pos + [0]*n_pos)
            est = RandomForestClassifier(
                n_estimators=30, class_weight='balanced', random_state=i
            ).fit(X_tr, y_tr)
            self.estimators_.append(est)
            if len(held) > 0:
                held_scores.append(
                    est.predict_proba(X_unlabeled[held])[:, 1].mean())
        self.c_ = np.mean(held_scores)
        return self

    def predict_proba_calibrated(self, X):
        raw = np.mean([e.predict_proba(X)[:, 1]
                        for e in self.estimators_], axis=0)
        return np.clip(raw / (self.c_ + 1e-8), 0, 1)'''
)

# =========================================================================
# 6.4 FULL ACTIVE LEARNING LOOP
# =========================================================================
doc.add_heading('6.4 Full Active Learning Loop Implementation', level=2)

add_code(doc,
'''def run_active_learning(X_labeled_init, y_labeled_init,
                        X_pool_init, y_pool_init, typo_pool_init,
                        acquisition='cooks', n_query=30, n_rounds=10,
                        seed=42):
    X_L, y_L = X_labeled_init.copy(), y_labeled_init.copy()
    X_U, y_U = X_pool_init.copy(), y_pool_init.copy()
    typo_U = typo_pool_init.copy()
    history = []

    for rnd in range(1, n_rounds + 1):
        model = LogisticRegression(
            class_weight='balanced', max_iter=1000, random_state=seed
        ).fit(X_L, y_L)

        if acquisition == 'cooks':
            scores = prospective_cooks_acquisition(model, X_L, y_L, X_U)
            query_idx = diverse_acquisition(X_U, scores, n_query)
        elif acquisition == 'uncertainty':
            scores = uncertainty_acquisition(model, X_U)
            query_idx = diverse_acquisition(X_U, scores, n_query)
        elif acquisition == 'random':
            query_idx = rng.choice(len(X_U), n_query, replace=False)

        new_y = y_U[query_idx]
        # ... update pools, record metrics ...
        X_L = np.vstack([X_L, X_U[query_idx]])
        y_L = np.concatenate([y_L, new_y])
        X_U = np.delete(X_U, query_idx, axis=0)
        y_U = np.delete(y_U, query_idx, axis=0)

    return pd.DataFrame(history), X_L, y_L'''
)

# =========================================================================
# 6.5 EVALUATION
# =========================================================================
doc.add_heading('6.5 Evaluation: Measuring Active Learning Efficiency', level=2)

doc.add_paragraph(
    'The key metric is not just model performance \u2014 it is the hit rate per round: the fraction of queried '
    'accounts that are confirmed high-risk. A well-designed acquisition function should show a declining but '
    'still above-random hit rate across rounds as the easy positives are exhausted.'
)

met = doc.add_table(rows=1, cols=3)
met.style = 'Table Grid'
for i, h in enumerate(['Metric', 'Definition', 'Target']):
    met.rows[0].cells[i].text = h
    for p in met.rows[0].cells[i].paragraphs:
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(9)

metric_rows = [
    ['Hit Rate per Round', 'New positives / accounts queried', '> 3\u00d7 baseline positive rate'],
    ['AUC-PR', 'Area under precision-recall curve', 'Primary model metric'],
    ['Recall @ k%', 'True positives in top-k% risk scores', 'Regulatory floor (e.g. \u226575%)'],
    ['Investigator Efficiency', 'SARs filed / investigations opened', 'Operational KPI'],
    ['Learning Curve Slope', '\u0394AP per labeled positive added', 'Should be decreasing (diminishing returns)'],
]
for row_data in metric_rows:
    add_table_row(met, row_data)

# =========================================================================
# 7. QUADRANT ANALYSIS
# =========================================================================
doc.add_heading('7. Quadrant Analysis for Acquisition Priority', level=1)

doc.add_paragraph(
    'Every account in the unlabeled pool can be placed in a 2\u00d72 quadrant defined by its leverage '
    '(unusual feature profile) and its prospective residual (model confidence it is low-risk). This provides '
    'an intuitive, auditable prioritization framework:'
)

qt = doc.add_table(rows=3, cols=3)
qt.style = 'Table Grid'
qt.rows[0].cells[0].text = ''
qt.rows[0].cells[1].text = 'HIGH Residual'
qt.rows[0].cells[2].text = 'LOW Residual'
qt.rows[1].cells[0].text = 'HIGH Leverage'
qt.rows[1].cells[1].text = (
    'ACQUIRE FIRST\n'
    'Unusual account AND model confident it is low-risk. '
    'Highest prospective Cook\'s D. Highest typology risk.'
)
qt.rows[1].cells[2].text = (
    'Monitor Only\n'
    'Unusual account but model handles it well. Watch for concept drift.'
)
qt.rows[2].cells[0].text = 'LOW Leverage'
qt.rows[2].cells[1].text = (
    'Monitor & Feature-Check\n'
    'Typical account the model mispredicts. Review features for data quality issues.'
)
qt.rows[2].cells[2].text = (
    'Safe to Defer\n'
    'Typical account, model confident. Low acquisition value. Deprioritize.'
)

# bold headers
for i in range(3):
    for p in qt.rows[0].cells[i].paragraphs:
        for r in p.runs:
            r.bold = True
for row in qt.rows[1:]:
    for p in row.cells[0].paragraphs:
        for r in p.runs:
            r.bold = True

# =========================================================================
# 8. SR 11-7 ALIGNMENT
# =========================================================================
doc.add_heading('8. SR 11-7 Alignment and Model Risk Management', level=1)

doc.add_paragraph(
    'The influence-function-based active learning framework has direct implications for '
    'SR 11-7 model validation requirements:'
)

items = [
    ('Conceptual soundness', 'The acquisition strategy is grounded in classical statistical theory '
     '(Cook 1977, Hampel 1974, Elkan & Noto 2008). Validators can examine and challenge the theoretical basis.'),
    ('Outcome analysis', 'Hit rates per round are auditable metrics demonstrating that the acquisition '
     'function outperforms random selection. This is empirical evidence of model improvement.'),
    ('Ongoing monitoring', "Cook's distance computed on live data flags accounts that are newly influential "
     '\u2014 an early warning system for concept drift and typology evolution.'),
    ('Data quality', 'High-leverage, low-residual accounts (blue quadrant) that cluster unexpectedly may '
     'indicate data pipeline issues, not true risk \u2014 a model-risk-aware diagnostic.'),
    ('Documentation', 'Every acquisition decision is reproducible from the acquisition score, satisfying '
     'model governance audit trail requirements.'),
]
for title, desc in items:
    p = doc.add_paragraph()
    run = p.add_run(f'{title}: ')
    run.bold = True
    p.add_run(desc)

add_key_insight(doc,
    'SR 11-7 Note: Sample acquisition strategy should be documented in the Model Development Document (MDD) '
    'with justification for the acquisition function choice, the labeling budget per round, the oracle process '
    '(investigator review protocol), and performance benchmarks against random sampling.'
)

# =========================================================================
# 9. SYNTHETIC DATA DESIGN
# =========================================================================
doc.add_heading('9. Synthetic Data Design', level=1)

doc.add_paragraph(
    'The companion notebook generates a synthetic AML dataset with 10,000 accounts (1% positive rate) '
    'and three distinct laundering typologies. The data is designed with realistic overlap between normal '
    'and suspicious accounts \u2014 typologies are not trivially separable.'
)

doc.add_heading('9.1 Feature Definitions', level=2)

feat_table = doc.add_table(rows=1, cols=3)
feat_table.style = 'Table Grid'
for i, h in enumerate(['Feature', 'Description', 'AML Relevance']):
    feat_table.rows[0].cells[i].text = h
    for p in feat_table.rows[0].cells[i].paragraphs:
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(9)

feat_rows = [
    ['txn_velocity', 'Transactions per day', 'High velocity signals layering or structuring'],
    ['avg_txn_amount', 'Average transaction amount ($K)', 'Large amounts signal placement or integration'],
    ['counterparty_count', 'Unique counterparties', 'Few = shell company; many = layering network'],
    ['geographic_risk', 'Weighted risk score of jurisdictions', 'High-risk jurisdictions signal offshore typologies'],
    ['cash_ratio', 'Fraction of cash transactions', 'High cash ratio signals placement stage'],
    ['account_age_months', 'Months since account opened', 'New accounts signal rapid movement typology'],
    ['cross_border_freq', 'Cross-border transactions per month', 'Cross-border signals offshore laundering'],
    ['txn_count_near_ctr', 'Transactions near CTR threshold ($10K)', 'Key structuring signal'],
]
for row_data in feat_rows:
    add_table_row(feat_table, row_data)

doc.add_heading('9.2 Typologies', level=2)

doc.add_paragraph(
    'Three laundering typologies are embedded with subtle distributional shifts:\n\n'
    '1. Structuring: Slightly elevated near-CTR transaction counts and velocity. '
    'The key differentiator is txn_count_near_ctr.\n\n'
    '2. Rapid movement: Higher velocity, larger amounts, more counterparties, newer accounts, '
    'more cross-border activity. A multi-feature shift.\n\n'
    '3. Shell company: Fewer counterparties, larger amounts, high geographic risk, high cash ratio. '
    'The signature is the combination of few counterparties with high amounts.\n\n'
    'Gaussian noise (30% of feature standard deviation) is added to all features to ensure '
    'realistic overlap between normal and suspicious populations.'
)

doc.add_heading('9.3 Experimental Setup', level=2)

doc.add_paragraph(
    'The notebook splits the data into:\n\n'
    '\u2022 Labeled seed: 200 accounts (5 confirmed positives, 195 negatives) \u2014 mimicking a '
    'small initial investigation set\n\n'
    '\u2022 Unlabeled pool: 9,800 accounts (95 hidden positives) \u2014 the population from which '
    'active learning selects\n\n'
    'Features are standardized (zero mean, unit variance) before modeling. The baseline logistic '
    'regression with class_weight="balanced" achieves AUC-PR \u2248 0.47 on the pool \u2014 far above '
    'random (0.01) but far below perfect, demonstrating a genuinely hard classification problem '
    'where active learning can add value.'
)

# =========================================================================
# 10. SUMMARY
# =========================================================================
doc.add_heading('10. Summary', level=1)

st = doc.add_table(rows=1, cols=3)
st.style = 'Table Grid'
for i, h in enumerate(['Concept', 'Formula', 'AML Acquisition Role']):
    st.rows[0].cells[i].text = h
    for p in st.rows[0].cells[i].paragraphs:
        for r in p.runs:
            r.bold = True
            r.font.size = Pt(9)

summary_rows = [
    ['Leverage', 'h_ii = w_i x_i\u1d40(X\u1d40WX)^{-1}x_i', 'Unusual account \u2014 typology signal'],
    ['Response Residual', 'r_i = y_i \u2212 p\u0302_i', 'Model underestimates risk'],
    ['Pearson Residual', 'r_i / \u221a(p\u0302_i(1\u2212p\u0302_i))', 'Standardized misprediction'],
    ['Influence Function', '\u2212(X\u1d40WX)^{-1} x_i r_i', 'Parameter shift if labeled'],
    ["Cook's Distance", 'h_ii r_i\u00b2 / p(1\u2212h_ii)\u00b2', 'Total influence = acquisition score'],
    ['DFFITS', 'r_i \u221a(h_ii/(1\u2212h_ii))', 'Signed prediction shift'],
    ["Prospective Cook's D", 'h_ii(unl) \u00d7 (1\u2212p\u0302)\u00b2 / p(1\u2212h_ii)\u00b2', 'Active learning acquisition function'],
    ['PU Calibration', 'P(y=1|x) = P(s=1|x) / c', 'Corrects for unlabeled \u2260 negative'],
]
for row_data in summary_rows:
    add_table_row(st, row_data)

add_key_insight(doc,
    'Core identity: Influence Function = Leverage \u00d7 Residual. Cook\u2019s distance is its squared norm. '
    "Active learning acquisition is its prospective evaluation on the unlabeled pool. "
    "These are not separate concepts \u2014 they are the same statistical object viewed from different "
    "vantage points in time."
)

# =========================================================================
# REFERENCES
# =========================================================================
doc.add_heading('References', level=1)

refs = [
    'Cook, R.D. (1977). Detection of influential observations in linear regression. Technometrics, 19(1), 15-18.',
    'Hampel, F.R. (1974). The influence curve and its role in robust estimation. Journal of the American Statistical Association, 69(346), 383-393.',
    'Elkan, C. & Noto, K. (2008). Learning classifiers from only positive and unlabeled data. KDD 2008.',
    'Koh, P.W. & Liang, P. (2017). Understanding black-box predictions via influence functions. ICML 2017.',
    'Settles, B. (2009). Active learning literature survey. Computer Sciences Technical Report 1648, University of Wisconsin-Madison.',
    'Board of Governors of the Federal Reserve System (2011). SR 11-7: Guidance on model risk management.',
]
for ref in refs:
    doc.add_paragraph(ref, style='List Bullet')

# =========================================================================
# SAVE
# =========================================================================
output_path = r'C:\Users\asudj\active-learning\aml_active_learning_tutorial_paper.docx'
doc.save(output_path)
print(f'Tutorial paper saved to: {output_path}')
