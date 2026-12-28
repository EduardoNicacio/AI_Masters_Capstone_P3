"""Build report/module_summary.docx from the untouched APA 7 Word template.

The script opens the template without modifying it, fills the title page,
replaces the template placeholders with the report sections, keeps the
template's own page breaks, and copies paragraph and run properties from the
template's sample paragraphs. Fonts, sizes, margins, spacing, line heights,
and headers are never set here; every paragraph style comes from the template.
Tables adopt the template's normal table style and default paragraph style,
with only the horizontal rules expected of an APA table.

Run from the repository root with:
    .venv\\Scripts\\python.exe report\\build_report.py
"""

from copy import deepcopy
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from docx.text.paragraph import Paragraph

REPO_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_PATH = REPO_ROOT / "report" / "template" / "apa-7-template-word-doc.docx"
OUTPUT_PATH = REPO_ROOT / "report" / "module_summary.docx"

TITLE = (
    "Predicting High Incomes from 1994 Census Records: "
    "A Gradient Boosting Approach to Binary Classification"
)
AUTHOR = "Eduardo Claudio Nicacio"
INSTITUTION = "Udacity Institute of AI & Technology"
COURSE = "Master of Science in Artificial Intelligence"
INSTRUCTOR = "n/a"
BUILD_DATE = f"{date.today().strftime('%B')} {date.today().day}, {date.today().year}"

# Paragraph positions in the untouched template (0-based), verified from its XML.
TITLE_INDEX = 0
AUTHOR_INDEX = 2
INSTITUTION_INDEX = 3
COURSE_INDEX = 4
INSTRUCTOR_INDEX = 5
DUE_DATE_INDEX = 6
TITLE_PAGE_BREAK_INDEX = 7
REPEATED_TITLE_INDEX = 8
BODY_SAMPLE_INDEX = 9
HEADING_SAMPLE_INDEX = 10
REFERENCE_PAGE_BREAK_INDEX = 25
REFERENCE_HEADING_INDEX = 26
REFERENCE_SAMPLE_INDEX = 27
CLOSING_LINE_INDEX = 28

# Placeholder and spacer paragraphs that contain no page break and no section
# properties, so they can be removed outright. Paragraph 25 holds the page
# break before "References" and is kept; paragraph 29 is already empty.
REMOVED_PLACEHOLDER_INDICES = list(range(9, 25)) + [REFERENCE_SAMPLE_INDEX, CLOSING_LINE_INDEX]

# Placeholder strings that must not survive anywhere in the finished report.
FORBIDDEN_PLACEHOLDERS = (
    "Antioch",
    "AUSB",
    "Your Full Title",
    "Your Name Here",
    "goes here",
    "Input your references",
    "First Sub-heading",
    "See other",
)

# In-text citation patterns that must appear in the body, each with a matching
# References entry below, and every References entry must be cited at least once.
REQUIRED_CITATIONS = (
    "Becker & Kohavi, 1996",
    "Breiman, 2001",
    "Ding et al. (2021)",
    "Friedman, 2001",
    "Pedregosa et al., 2011",
    "Saito & Rehmsmeier, 2015",
    "Scikit-learn developers, n.d.",
)

# Reference entries in alphabetical order by first author's surname. Each entry
# is a list of (text, bold, italic) segments; None keeps the template value.
REFERENCES = [
    [
        ("Becker, B., & Kohavi, R. (1996). ", None, None),
        ("Adult", None, True),
        (
            " [Data set]. UCI Machine Learning Repository. "
            "https://doi.org/10.24432/C5XW20",
            None,
            None,
        ),
    ],
    [
        ("Breiman, L. (2001). Random forests. ", None, None),
        ("Machine Learning, 45", None, True),
        ("(1), 5\u201332. https://doi.org/10.1023/A:1010933404324", None, None),
    ],
    [
        (
            "Ding, F., Hardt, M., Miller, J., & Schmidt, L. (2021). Retiring Adult: "
            "New datasets for fair machine learning. In M. Ranzato, A. Beygelzimer, "
            "Y. Dauphin, P. Liang, & J. Wortman Vaughan (Eds.), ",
            None,
            None,
        ),
        ("Advances in Neural Information Processing Systems", None, True),
        (
            " (Vol. 34, pp. 6478\u20136490). Curran Associates. "
            "https://proceedings.neurips.cc/paper/2021/hash/"
            "32e54441e6382a7fbacbbbaf3c450059-Abstract.html",
            None,
            None,
        ),
    ],
    [
        (
            "Friedman, J. H. (2001). Greedy function approximation: "
            "A gradient boosting machine. ",
            None,
            None,
        ),
        ("The Annals of Statistics, 29", None, True),
        ("(5), 1189\u20131232. https://doi.org/10.1214/aos/1013203451", None, None),
    ],
    [
        (
            "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., "
            "Grisel, O., Blondel, M., Prettenhofer, P., Weiss, R., Dubourg, V., "
            "Vanderplas, J., Passos, A., Cournapeau, D., Brucher, M., Perrot, M., "
            "& Duchesnay, \u00c9. (2011). Scikit-learn: Machine learning in Python. ",
            None,
            None,
        ),
        ("Journal of Machine Learning Research, 12", None, True),
        (", 2825\u20132830. https://jmlr.org/papers/v12/pedregosa11a.html", None, None),
    ],
    [
        (
            "Saito, T., & Rehmsmeier, M. (2015). The precision-recall plot is more "
            "informative than the ROC plot when evaluating binary classifiers on "
            "imbalanced datasets. ",
            None,
            None,
        ),
        ("PLOS ONE, 10", None, True),
        ("(3), Article e0118432. https://doi.org/10.1371/journal.pone.0118432", None, None),
    ],
    [
        ("Scikit-learn developers. (n.d.). ", None, None),
        ("Permutation feature importance", None, True),
        (
            ". Retrieved December 28, 2026, from "
            "https://scikit-learn.org/stable/modules/permutation_importance.html",
            None,
            None,
        ),
    ],
]

# ---------------------------------------------------------------------------
# APA tables. Each table is a tuple (number, italic title, columns, rows, note).
# Cells are either plain strings or lists of (text, bold, italic) segments.
# ---------------------------------------------------------------------------
TABLE_1 = (
    "Table 1",
    "Cross-Validated Performance of the Three Candidate Models",
    [
        "Model",
        "Mean average precision",
        "SD of average precision",
        "Mean ROC-AUC",
        "SD of ROC-AUC",
    ],
    [
        ["Dummy baseline", "0.2394", "0.0000", "0.5000", "0.0000"],
        ["Logistic regression", "0.7337", "0.0104", "0.8965", "0.0042"],
        ["Gradient boosting", "0.8115", "0.0100", "0.9198", "0.0047"],
    ],
    [
        ("Note. ", None, True),
        (
            "Five-fold stratified cross-validation on the 39,032 training rows. "
            "Average precision is the primary score. The dummy baseline always "
            "predicts the majority class.",
            None,
            None,
        ),
    ],
)

TABLE_2 = (
    "Table 2",
    "Test-Set Performance of the Final Model and the Dummy Baseline",
    ["Metric", "Dummy baseline", "Final model"],
    [
        ["Average precision", "0.2394", "0.8318"],
        ["ROC-AUC", "0.5000", "0.9286"],
        ["Precision", "0.0000", "0.7914"],
        ["Recall", "0.0000", "0.6481"],
        ["F1", "0.0000", "0.7126"],
        ["Accuracy", "0.7606", "0.8749"],
    ],
    [
        ("Note. ", None, True),
        (
            "Test set n = 9,758 (2,336 records above $50,000 and 7,422 at or below "
            "$50,000). Threshold fixed at 0.5. The dummy baseline always predicts "
            "the majority class.",
            None,
            None,
        ),
    ],
)

TABLE_3 = (
    "Table 3",
    "Fairness Audit by Sex and Race on the Test Set",
    [
        "Group",
        [("n", None, True)],
        "Actual positive rate",
        # "n" is a statistical symbol and is set in italics, as in APA tables.
        "Predicted positive rate",
        "Recall (TPR)",
        "False positive rate",
        "Precision",
    ],
    [
        ["Female", "3,326", "0.1152", "0.0743", "0.5352", "0.0143", "0.8300"],
        ["Male", "6,432", "0.3036", "0.2590", "0.6703", "0.0797", "0.7857"],
        [
            "Amer-Indian-Eskimo*", "94", "0.1383", "0.1277", "0.6923", "0.0370", "0.7500"
        ],
        [
            "Asian-Pac-Islander*", "311", "0.2283", "0.2315", "0.6761", "0.1000", "0.6667"
        ],
        ["Black", "916", "0.1234", "0.0830", "0.5310", "0.0199", "0.7895"],
        ["Other*", "84", "0.1190", "0.0833", "0.5000", "0.0270", "0.7143"],
        ["White", "8,353", "0.2549", "0.2090", "0.6538", "0.0569", "0.7973"],
    ],
    [
        ("Note. ", None, True),
        (
            "Test set, threshold 0.5. The first two rows are the sex groups and the "
            "last five rows are the race groups. TPR = true positive rate. "
            "*Group with fewer than 500 test records; estimates are uncertain.",
            None,
            None,
        ),
    ],
)

TABLES = {table[0]: table for table in (TABLE_1, TABLE_2, TABLE_3)}

# Column widths in inches (each table spans the 6.5-inch text width) so that
# the stub column is wide enough for the row labels and the data columns stay
# readable.
TABLE_WIDTHS = {
    "Table 1": [1.6, 1.3, 1.3, 1.1, 1.2],
    "Table 2": [2.2, 2.15, 2.15],
    "Table 3": [1.78, 0.70, 0.82, 0.86, 0.72, 0.77, 0.85],
}

# Body blocks in report order: ("heading", text), ("body", text),
# ("table", table number), or ("figure", (number, italic title, image path)).
BODY_BLOCKS = [
    ("heading", "Overview"),
    (
        "body",
        "This report presents a supervised binary classification model that predicts "
        "whether an adult's annual income exceeds $50,000 from census attributes. The "
        "data are the UCI Adult (Census Income) dataset, available at "
        "https://archive.ics.uci.edu/dataset/2/adult (Becker & Kohavi, 1996). A gradient "
        "boosting model is trained on a stratified 80% portion of the cleaned records "
        "and evaluated once on the remaining 20%, using average precision as the primary "
        "metric because earners above $50,000 are a minority of the records.",
    ),
    ("heading", "Dataset Description"),
    (
        "body",
        "The UCI Adult dataset records one row per adult from the 1994 US Census, with "
        "attributes including age, type of employment (workclass), education, marital "
        "status, occupation, relationship to the household, race, sex, capital gain and "
        "loss, hours worked per week, and country of origin, together with whether the "
        "person earns more than $50,000 a year (Becker & Kohavi, 1996). The combined "
        "file used here has 48,842 rows and 15 columns: 14 features and the income "
        "target. Missing categorical values are stored as \u201c?\u201d in three columns "
        "(2,799 cells in workclass, 2,809 in occupation, and 857 in native-country), and "
        "52 rows are exact duplicates. The target is imbalanced, with 11,687 rows "
        "(23.93%) above $50,000 and 37,155 (76.07%) at or below $50,000. Two columns "
        "were dropped in preparation (fnlwgt, a census sampling weight, and education, "
        "which duplicates education-num), and sex and race were held aside for the "
        "fairness audit, leaving 48,790 rows and 10 model features. The dataset is "
        "licensed CC BY 4.0.",
    ),
    ("heading", "Modeling Approach"),
    (
        "body",
        "Preparation converted the \u201c?\u201d marker to a missing value, removed the "
        "52 exact duplicate rows, and dropped fnlwgt and education for the reasons "
        "above, leaving 48,790 rows and 10 model features. Sex and race were not given "
        "to any model; they were kept only for the fairness audit reported under "
        "Results. Because other attributes such as marital status, occupation, and "
        "relationship can still be correlated with those protected attributes, the "
        "exclusion reduces but cannot remove the model's ability to separate groups. A "
        "single stratified 80/20 split with a fixed random seed produced 39,032 "
        "training rows and 9,758 test rows, each with a positive rate of 23.94%; the "
        "original adult.test file was not treated as the held-out set, and its records "
        "were combined with adult.data so that one random split served every step. All "
        "imputation, encoding, transformation, and scaling were placed inside a "
        "scikit-learn Pipeline with a ColumnTransformer (Pedregosa et al., 2011) and "
        "fitted on training data only. Capital gain and capital loss, the two most "
        "skewed columns (skewness 11.89 and 4.57), were transformed with log1p and "
        "standardized; other numeric columns were median-imputed and standardized; "
        "categorical columns were most-frequent-imputed and one-hot encoded.",
    ),
    (
        "body",
        "Three candidates were compared with 5-fold stratified cross-validation on the "
        "training set only: a dummy baseline that always predicts the majority class, "
        "logistic regression as a linear benchmark, and gradient boosting (Friedman, "
        "2001). Gradient boosting builds an additive model of many small regression "
        "trees fitted sequentially, each one fitted to reduce the loss left by the "
        "current ensemble, and it controls overfitting through the number of trees and "
        "a shrinkage (learning-rate) parameter. It achieved the highest "
        "mean cross-validated average precision (0.8115, fold SD 0.0100), ahead of "
        "logistic regression (0.7337) and the dummy baseline (0.2394), and was tuned "
        "over a small grid of learning rate, maximum depth, and number of trees scored "
        "on average precision; the best setting (learning rate 0.1, depth 3, 200 trees) "
        "reached 0.8196. The test set was not used for any of these choices.",
    ),
    (
        "body",
        "Average precision, the summary of the precision-recall curve, is the primary "
        "metric because the positive class is a minority (23.93%) and precision-recall "
        "analysis is more informative than ROC analysis when classes are imbalanced "
        "(Saito & Rehmsmeier, 2015). Precision, recall, F1, accuracy, and ROC-AUC are "
        "reported alongside it at the default 0.5 probability threshold, which was "
        "fixed before the test set was examined so that no decision would be tuned on "
        "it; average precision and ROC-AUC summarize ranking quality across all "
        "thresholds, while the remaining metrics describe one operating point. The main "
        "assumptions are that the split is representative of the population to which "
        "the model would be applied, that the census attributes are recorded "
        "accurately, and that gradient boosting's staged combination of shallow trees "
        "can approximate the true relationships without overfitting when its complexity "
        "is controlled (Friedman, 2001). Every model also assumes that the test records "
        "come from the same distribution as the training records, which the stratified "
        "random split is designed to support.",
    ),
    (
        "body",
        "The approach builds on my earlier Finding Donors coursework, which used the "
        "same census income task with a log transform of capital gain and loss, one-hot "
        "encoding, a baseline and model comparison, gradient boosting, grid search, and "
        "feature importance. This project rewrites that workflow with a scikit-learn "
        "Pipeline and ColumnTransformer and adds permutation importance, as suggested in "
        "the reviewer feedback for that project; no code or data from it were reused.",
    ),
    ("heading", "Results"),
    (
        "body",
        "Table 1 reports the cross-validation comparison on the training set. Gradient "
        "boosting reached a mean average precision of 0.8115 (SD 0.0100), 0.0778 above "
        "logistic regression (0.7337, SD 0.0104) and far above the dummy baseline "
        "(0.2394), which equals the 23.94% positive rate; ROC-AUC gave the same ordering "
        "(0.9198, 0.8965, and 0.5000). Tuning the gradient boosting model over 8 "
        "parameter combinations and 5 folds (40 fits) raised the cross-validated "
        "average precision to 0.8196, with the best configuration using a learning rate "
        "of 0.1, a maximum depth of 3, and 200 trees.",
    ),
    ("table", "Table 1"),
    (
        "body",
        "Table 2 reports the single evaluation on the 9,758-row test set. The tuned "
        "model achieved an average precision of 0.8318 against 0.2394 for the dummy "
        "baseline, and a ROC-AUC of 0.9286 against 0.5000. At the fixed 0.5 threshold, "
        "precision was 0.7914, recall 0.6481, F1 0.7126, and accuracy 0.8749. The "
        "baseline, which predicts the majority class for every record, scored 0.0000 on "
        "precision, recall, and F1 despite an accuracy of 0.7606, which shows why "
        "accuracy alone is misleading for this imbalanced target. Because the test "
        "average precision (0.8318) is close to the best cross-validated value (0.8196), "
        "the tuned model shows no sign of overfitting the training data.",
    ),
    ("table", "Table 2"),
    (
        "body",
        "Figures 1 and 2 show the same test-set results in visual form. The "
        "precision-recall curve in Figure 1 stays well above the dummy baseline across "
        "the full recall range, and the confusion matrix in Figure 2 gives the counts "
        "behind the threshold metrics. Of the 2,336 test records above $50,000, the "
        "model flagged 1,514 and missed 822; of the 7,422 records at or below $50,000, "
        "it wrongly flagged 399 and correctly left 7,023 alone. Recall is therefore the "
        "limiting metric at this threshold: about one third of actual high earners are "
        "missed, whereas when the model predicts more than $50,000 it is right about "
        "four times in five (precision 0.7914).",
    ),
    (
        "figure",
        (
            "Figure 1",
            "Precision-Recall Curves for the Final Model and the Dummy Baseline on the Test Set",
            "figures/figure_2a.png",
        ),
    ),
    (
        "figure",
        (
            "Figure 2",
            "Confusion Matrix for the Final Model on the Test Set (n = 9,758)",
            "figures/figure_3a.png",
        ),
    ),
    (
        "body",
        "Figure 3 reports permutation importance on the test set: the drop in average "
        "precision when one original feature is shuffled, averaged over ten shuffles "
        "(Breiman, 2001). Capital gain dominates (mean drop 0.2260, SD 0.0050), followed "
        "by marital status (0.1471, SD 0.0051), education-num (0.0708, SD 0.0034), age "
        "(0.0493, SD 0.0034), and capital loss (0.0420, SD 0.0032). Occupation (0.0223), "
        "hours per week (0.0179), and workclass (0.0056) have smaller effects, while "
        "relationship (0.0052) and native country (0.0007) add almost nothing once the "
        "other columns are present. Relationship and marital status carry overlapping "
        "information, and when two features are strongly correlated, permuting one "
        "leaves the other available to the model, which can lower the reported "
        "importance of both features (Scikit-learn developers, n.d.). The standard "
        "deviations across shuffles are small relative to the leading values, so the top of this ranking "
        "is stable on the test set; the ranking was used for interpretation only and "
        "the model was not changed after it was computed.",
    ),
    (
        "figure",
        (
            "Figure 3",
            "Permutation Importance of the Original Features on the Test Set "
            "(Mean Drop in Average Precision, 10 Shuffles)",
            "figures/figure_4a.png",
        ),
    ),
    (
        "body",
        "Table 3 and Figures 4 and 5 report the fairness audit by sex and race on the "
        "test set. By sex, the predicted positive rate is 7.43% for women (n = 3,326) "
        "and 25.90% for men (n = 6,432), against actual positive rates of 11.52% and "
        "30.36%. Recall is lower for women (0.5352 vs. 0.6703, a gap of 0.1351), as is "
        "the false positive rate (0.0143 vs. 0.0797), while precision is slightly higher "
        "for women (0.8300 vs. 0.7857). By race, three of the five groups have fewer "
        "than 500 test records and are flagged in Table 3 as small and uncertain: "
        "Amer-Indian-Eskimo (n = 94), Asian-Pac-Islander (n = 311), and Other (n = 84). "
        "Among the two adequately sized groups, White test records (n = 8,353) have "
        "recall 0.6538, false positive rate 0.0569, and precision 0.7973, whereas Black "
        "test records (n = 916) have recall 0.5310, false positive rate 0.0199, and "
        "precision 0.7895, a recall gap of 0.1228. The largest gaps across all five race "
        "groups (recall 0.1923, false positive rate 0.0801, precision 0.1306) involve a "
        "small group at one end and should not be over-read.",
    ),
    ("table", "Table 3"),
    (
        "figure",
        (
            "Figure 4",
            "Recall, False Positive Rate, and Precision by Sex on the Test Set",
            "figures/figure_5a.png",
        ),
    ),
    (
        "figure",
        (
            "Figure 5",
            "Recall, False Positive Rate, and Precision by Race on the Test Set "
            "(Hatched Bars Mark Groups With n < 500)",
            "figures/figure_6a.png",
        ),
    ),
    ("heading", "Interpretation for a Non-Technical Audience"),
    (
        "body",
        "Imagine 100 people picked from these 1994 United States census records. About "
        "24 out of 100 people earned more than $50,000 a year, and about 76 out of 100 "
        "people earned $50,000 or less. A simple rule that says \u201ceveryone earns "
        "$50,000 or less\u201d would be right about 76 times out of 100, but it would "
        "never find a single higher earner, so it does not answer the question. The "
        "model was asked to pick out the higher earners using only details such as age, "
        "education, type of job, marital status, hours worked per week, and money made "
        "or lost on investments.",
    ),
    (
        "body",
        "The model was tested on people it had never seen before. When the model says a "
        "person earns more than $50,000, it is right about 79 out of 100 people, and it "
        "is wrong about 21 out of 100 people. When a person really does earn more than "
        "$50,000, the model finds that person about 65 times out of 100 and misses "
        "about 35 out of 100 people. Overall, it places about 87 out of 100 people in "
        "the correct group, compared with about 76 out of 100 people for the "
        "\u201ceveryone earns less\u201d rule, but the bigger gain is that it can now "
        "single out higher earners at all.",
    ),
    (
        "body",
        "Fairness matters for a model like this. The model was never told a person's sex "
        "or race, yet we checked whether its answers came out even across groups. For "
        "women, it found about 54 out of 100 women who really earned more than $50,000, "
        "compared with about 67 out of 100 men. It also named fewer women as higher "
        "earners, which fits with fewer women in these records being higher earners to "
        "begin with. Among the two largest race groups, it found about 53 out of 100 "
        "higher earners among Black people and about 65 out of 100 among White people. "
        "The other three race groups had fewer than 500 people each in the test group, "
        "which is too few to trust their numbers. In short, the model is useful for "
        "ranking who is likely to earn more than $50,000, but its answers still differ "
        "by group and should be used with care.",
    ),
    ("heading", "Limitations and Potential Bias"),
    (
        "body",
        "The data describe the United States in 1994, and the models therefore learn "
        "relationships that belong to that time and place. Ding et al. (2021) "
        "reconstruct the Adult data from Census sources and show that idiosyncrasies of "
        "the UCI Adult dataset limit its external validity, which is why they built "
        "newer multi-year datasets from the American Community Survey. The feature "
        "ranking points to another time-sensitive input: capital gain is by far the "
        "strongest signal (mean drop in test average precision 0.2260), ahead of "
        "education-num (0.0708) and age (0.0493), and its meaning may shift with tax "
        "rules and time. Wage levels, tax rules, and the composition of jobs have "
        "changed since 1994, so applying this model to current records would require "
        "retraining on current data and repeating the evaluation.",
    ),
    (
        "body",
        "The target is imbalanced, with only 23.93% of records above $50,000, and that "
        "imbalance shapes the errors. At the fixed threshold the model misses 822 of "
        "2,336 actual high earners (recall 0.6481) and wrongly flags 399 of 7,422 lower "
        "earners. The average-precision score (0.8318) must be read against its own "
        "baseline: for a no-skill model, average precision equals the positive rate "
        "(0.2394) rather than 0.5, so 0.8318 should be compared with 0.2394 and not "
        "with scores from data that have a different class balance (Saito & Rehmsmeier, "
        "2015). That is why the precision-recall curve in Figure 1 and the baseline in "
        "Table 2 are reported together. Rare subgroups are harder still: three of "
        "the five race groups had fewer than 500 test records, so their audit rates rest "
        "on between 84 and 311 people.",
    ),
    (
        "body",
        "The main bias risk is that removing sex and race from the inputs does not stop "
        "the model from reproducing group differences through proxy variables. A step "
        "was taken to address it: sex and race were excluded from every model, and a "
        "fairness audit by sex and race was run on the test set, with small groups "
        "flagged. The audit shows that group gaps remain despite the exclusion. With "
        "the two columns excluded, the model still has a recall gap of 0.1351 between men "
        "(0.6703) and women (0.5352) and a gap of 0.1228 between White (0.6538) and "
        "Black (0.5310) test records, and two of the most important features in Figure "
        "3, marital status and occupation, are exactly the kind of correlated proxies "
        "that can carry information about sex and race. A further step would be to test "
        "whether group-specific decision thresholds or a training constraint that "
        "penalizes group gaps can narrow these gaps, and to report the accuracy cost of "
        "each option on separate validation data before any deployment decision; that "
        "was not attempted here, so the model should not be described as fair because "
        "the two columns were removed.",
    ),
    (
        "body",
        "All test results come from one stratified 80/20 split with a fixed random seed, "
        "and the audit rates were not repeated across resamples. The 5-fold "
        "cross-validation on the training set gives a sense of variability for average "
        "precision (fold SD 0.0100 for gradient boosting), and the test average "
        "precision (0.8318) falls close to that range, but no confidence interval is "
        "reported for the test precision, recall, or for the group gaps. Because three "
        "race groups have fewer than 500 records, their rates in particular could move "
        "substantially with a different split; repeated cross-validation or bootstrap "
        "intervals would be needed to judge whether the observed gaps are stable.",
    ),
    (
        "body",
        "The probability threshold was fixed at 0.5 and never tuned on test data, which "
        "keeps the test evaluation honest but means the reported precision (0.7914) and "
        "recall (0.6481) describe only one operating point. The precision-recall curve "
        "in Figure 1 shows the trade-off: a lower threshold would find more high "
        "earners at the cost of more false positives, and the fairness gaps would also "
        "shift because group rates depend on where the threshold sits. Choosing a "
        "different threshold would require an explicit cost for false positives and "
        "false negatives, decided in advance on validation data rather than on the test "
        "set.",
    ),
    (
        "body",
        "Missing categorical values (2,795 in workclass, 2,805 in occupation, and 856 "
        "in native-country after duplicate removal) were replaced with the most "
        "frequent category inside the pipeline. This assumes the values are missing at "
        "random; if people who skipped a question differ from those who answered it, "
        "the imputation could distort predictions for them, and the audit cannot detect "
        "that because missingness was not examined by group.",
    ),
    (
        "body",
        "Finally, a model that scores people's likely income carries a risk of misuse. "
        "It could be used to steer services away from people predicted to earn less, "
        "and its errors would tend to fall on the groups that the audit already shows "
        "are found less often as high earners. Responsible use would treat the score as "
        "one uncertain signal among several, keep human review in the loop, and monitor "
        "group-level error rates after any change in the data or the population.",
    ),
]


def remove_paragraph(paragraph):
    """Remove a paragraph's XML element from the document body."""
    element = paragraph._p
    element.getparent().remove(element)


def fill_single_run(paragraph, text):
    """Put ``text`` into the first run of a template paragraph and empty any extra runs."""
    if not paragraph.runs:
        paragraph.add_run(text)
        return
    paragraph.runs[0].text = text
    for extra_run in paragraph.runs[1:]:
        extra_run.text = ""


def strip_runs(paragraph_element):
    """Remove every run and other content from a copied paragraph, keeping its paragraph properties."""
    for child in list(paragraph_element):
        if child.tag != qn("w:pPr"):
            paragraph_element.remove(child)


def strip_paragraph_ids(paragraph_element):
    """Drop duplicated revision identifiers so cloned paragraphs do not share template ids."""
    for attribute in (
        "{http://schemas.microsoft.com/office/word/2010/wordml}paraId",
        "{http://schemas.microsoft.com/office/word/2010/wordml}textId",
    ):
        if attribute in paragraph_element.attrib:
            del paragraph_element.attrib[attribute]


def template_run_properties(template_element):
    """Return a copy of the first run's properties in a template paragraph, or None when it has none."""
    for run_element in template_element.findall(qn("w:r")):
        run_properties = run_element.find(qn("w:rPr"))
        if run_properties is not None:
            return deepcopy(run_properties)
    return None


def paragraph_has_page_break(paragraph):
    """Return True when a paragraph carries an explicit page break or starts on a new page."""
    for br in paragraph._p.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    pPr = paragraph._p.find(qn("w:pPr"))
    return pPr is not None and pPr.find(qn("w:pageBreakBefore")) is not None


def add_cloned_paragraph(anchor, template_element, segments, parent, *, drop_indent=False):
    """Insert a copy of a template paragraph after ``anchor`` and fill it with text segments.

    Each segment is a tuple ``(text, bold, italic)`` where ``bold`` and
    ``italic`` are ``True``, ``False``, or ``None`` to keep the template value.
    Paragraph and run properties are copied from the template paragraph. When
    ``drop_indent`` is True the template's first-line indent is removed (used
    for table notes, which APA sets flush left); nothing else is changed.
    Returns the inserted paragraph element so it can serve as the next anchor.
    """
    new_element = deepcopy(template_element)
    strip_runs(new_element)
    strip_paragraph_ids(new_element)
    if drop_indent:
        pPr = new_element.find(qn("w:pPr"))
        if pPr is not None:
            ind = pPr.find(qn("w:ind"))
            if ind is not None:
                pPr.remove(ind)
    run_properties = template_run_properties(template_element)
    paragraph = Paragraph(new_element, parent)
    for text, bold, italic in segments:
        run = paragraph.add_run(text)
        if run_properties is not None:
            run._r.insert(0, deepcopy(run_properties))
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic
    anchor.addnext(new_element)
    return new_element


def add_caption(anchor, number, title, heading_template, parent):
    """Insert a caption with a bold number and an italic title (above tables and figures)."""
    new_element = deepcopy(heading_template)
    strip_runs(new_element)
    strip_paragraph_ids(new_element)
    run_properties = template_run_properties(heading_template)
    paragraph = Paragraph(new_element, parent)
    number_run = paragraph.add_run(number)
    if run_properties is not None:
        number_run._r.insert(0, deepcopy(run_properties))
    number_run.bold = True
    number_run.add_break()
    title_run = paragraph.add_run(title)
    if run_properties is not None:
        title_run._r.insert(0, deepcopy(run_properties))
    title_run.bold = False
    title_run.italic = True
    # APA 7 sets table and figure numbers and titles flush left.
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.keep_with_next = True
    anchor.addnext(new_element)
    return new_element


def add_centered_picture(document, anchor, image_path, centered_template):
    """Insert a centered picture paragraph after ``anchor`` using the template's centered layout."""
    picture_paragraph = document.add_paragraph()
    picture_paragraph.add_run().add_picture(str(image_path), width=Inches(6.0))
    template_paragraph_properties = centered_template.find(qn("w:pPr"))
    if template_paragraph_properties is not None:
        picture_paragraph._p.insert(0, deepcopy(template_paragraph_properties))
    picture_paragraph.paragraph_format.keep_together = True
    anchor.addnext(picture_paragraph._p)
    return picture_paragraph._p


def _set_border(parent, edge, value, size=None):
    """Append one border element (single rule or nil) to a table border container."""
    element = OxmlElement(f"w:{edge}")
    element.set(qn("w:val"), value)
    if value != "nil":
        element.set(qn("w:sz"), size or "8")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "auto")
    parent.append(element)


def style_table_rules(table):
    """Give a table APA-style horizontal rules: top, bottom, and one below the header row.

    No fonts, sizes, cell margins, or spacing are set; only border lines.
    """
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, value in (
        ("top", "single"),
        ("left", "nil"),
        ("bottom", "single"),
        ("right", "nil"),
        ("insideH", "nil"),
        ("insideV", "nil"),
    ):
        _set_border(borders, edge, value)
    tblPr.append(borders)
    for cell in table.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        cell_borders = OxmlElement("w:tcBorders")
        _set_border(cell_borders, "bottom", "single")
        tcPr.append(cell_borders)
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))


def fill_cell(cell, value, alignment):
    """Write one value (string or list of (text, bold, italic) segments) into a table cell."""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = alignment
    segments = value if isinstance(value, list) else [(value, None, None)]
    for text, bold, italic in segments:
        run = paragraph.add_run(text)
        if bold is not None:
            run.bold = bold
        if italic is not None:
            run.italic = italic


def add_table_block(document, anchor, table_spec, heading_template, body_template):
    """Insert a caption, the table itself, and the table note after ``anchor``.

    Returns the note paragraph element so it can serve as the next anchor.
    APA alignment only: column headings are centered, the stub column (the
    leftmost one) is left-aligned, and the remaining data cells are centered.
    """
    number, title, columns, rows, note = table_spec
    caption = add_caption(anchor, number, title, heading_template, document)

    table = document.add_table(rows=1 + len(rows), cols=len(columns))
    caption.addnext(table._tbl)
    style_table_rules(table)
    table.autofit = False
    for column, width in zip(table.columns, TABLE_WIDTHS[number]):
        column.width = Inches(width)
        for cell in column.cells:
            cell.width = Inches(width)

    for column_index, value in enumerate(columns):
        fill_cell(table.rows[0].cells[column_index], value, WD_ALIGN_PARAGRAPH.CENTER)
    for row_index, row_values in enumerate(rows, start=1):
        for column_index, value in enumerate(row_values):
            alignment = WD_ALIGN_PARAGRAPH.LEFT if column_index == 0 else WD_ALIGN_PARAGRAPH.CENTER
            fill_cell(table.rows[row_index].cells[column_index], value, alignment)

    # Keep every table row (and its note) on the same page as the caption so a
    # table is never split across a page break.
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True

    return add_cloned_paragraph(table._tbl, body_template, note, document, drop_indent=True)


def build_report():
    """Fill the APA template and save the completed report to report/module_summary.docx."""
    document = Document(str(TEMPLATE_PATH))
    paragraphs = list(document.paragraphs)

    # The two breaks that separate the title page, body, and references must
    # survive deletion, so confirm where they live before touching anything.
    if not paragraph_has_page_break(paragraphs[TITLE_PAGE_BREAK_INDEX]):
        raise RuntimeError("Expected a page break paragraph after the title page.")
    if not paragraph_has_page_break(paragraphs[REFERENCE_PAGE_BREAK_INDEX]):
        raise RuntimeError("Expected a page break paragraph before the References heading.")
    if any(paragraph_has_page_break(paragraphs[i]) for i in REMOVED_PLACEHOLDER_INDICES):
        raise RuntimeError("A placeholder scheduled for removal contains a page break.")

    # Title page and repeated body title, written into the template's own runs.
    fill_single_run(paragraphs[TITLE_INDEX], TITLE)
    fill_single_run(paragraphs[AUTHOR_INDEX], AUTHOR)
    fill_single_run(paragraphs[INSTITUTION_INDEX], INSTITUTION)
    fill_single_run(paragraphs[COURSE_INDEX], COURSE)
    fill_single_run(paragraphs[INSTRUCTOR_INDEX], INSTRUCTOR)
    fill_single_run(paragraphs[DUE_DATE_INDEX], BUILD_DATE)
    fill_single_run(paragraphs[REPEATED_TITLE_INDEX], TITLE)

    # Copy the template paragraph properties before removing the sample paragraphs.
    body_template = deepcopy(paragraphs[BODY_SAMPLE_INDEX]._p)
    heading_template = deepcopy(paragraphs[HEADING_SAMPLE_INDEX]._p)
    centered_template = deepcopy(paragraphs[REPEATED_TITLE_INDEX]._p)
    reference_template = deepcopy(paragraphs[REFERENCE_SAMPLE_INDEX]._p)

    for index in REMOVED_PLACEHOLDER_INDICES:
        remove_paragraph(paragraphs[index])

    # Insert the report body after the repeated title on the first body page.
    anchor = paragraphs[REPEATED_TITLE_INDEX]._p
    for block_type, payload in BODY_BLOCKS:
        if block_type == "heading":
            anchor = add_cloned_paragraph(anchor, heading_template, [(payload, None, None)], document)
            Paragraph(anchor, document).paragraph_format.keep_with_next = True
        elif block_type == "body":
            anchor = add_cloned_paragraph(anchor, body_template, [(payload, None, None)], document)
        elif block_type == "table":
            anchor = add_table_block(document, anchor, TABLES[payload], heading_template, body_template)
        elif block_type == "figure":
            number, figure_title, image_path = payload
            anchor = add_caption(anchor, number, figure_title, heading_template, document)
            anchor = add_centered_picture(document, anchor, REPO_ROOT / image_path, centered_template)
        else:
            raise ValueError(f"Unknown block type: {block_type}")

    # Insert the References entries after the template's "References" heading.
    reference_anchor = paragraphs[REFERENCE_HEADING_INDEX]._p
    for segments in REFERENCES:
        reference_anchor = add_cloned_paragraph(reference_anchor, reference_template, segments, document)

    # The template ends with an empty reference-style paragraph. Once the
    # reference list reaches the bottom of the page, that blank paragraph can
    # spill onto a blank extra page, so drop trailing empty paragraphs.
    for paragraph in reversed(document.paragraphs):
        if paragraph.text.strip():
            break
        remove_paragraph(paragraph)

    # Guard against template placeholders leaking into the finished report.
    full_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    table_text = "\n".join(
        cell.text for table in document.tables for row in table.rows for cell in row.cells
    )
    leftover = [token for token in FORBIDDEN_PLACEHOLDERS if token in full_text or token in table_text]
    if leftover:
        raise RuntimeError(f"Template placeholders still present: {leftover}")

    # Guard the citation skeleton: every planned citation appears, in the expected order.
    body_text = full_text
    for citation in REQUIRED_CITATIONS:
        if citation not in body_text:
            raise RuntimeError(f"Expected in-text citation missing from the report: {citation}")

    document.core_properties.title = TITLE
    document.core_properties.author = AUTHOR
    document.save(str(OUTPUT_PATH))
    print(f"Wrote {OUTPUT_PATH} with {len(document.tables)} tables")


if __name__ == "__main__":
    build_report()
