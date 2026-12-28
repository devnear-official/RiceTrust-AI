"""Builds RiceTrust_Journal_Manuscript_IRJIST.docx inside the official IRJIST Word template.
Usage: python build_manuscript.py path/to/IRJIST_template.docx"""
import sys, copy
from docx import Document
from docx_kit import *
d = Document(sys.argv[1]); d.styles.add_style("Caption", 1, True).base_style = d.styles["Normal"]; body = d.element.body; el = list(body); k = Kit(d, width=2.95); kids = lambda: list(body)
from docx.text.paragraph import Paragraph
def refill(e, text, **kw):
    p = Paragraph(e, d._body); [x.getparent().remove(x) for x in list(e) if not x.tag.endswith("}pPr")]; k._runs(p, text, **kw); return p
h_num, h_plain, tail = copy.deepcopy(el[13]), copy.deepcopy(el[55]), el[76:79]
refill(el[0], "Rice Variety Classification That Knows When to Hold Back: Calibration, Conformal Prediction and Tests on Unseen Varieties", size=18, bold=True, color=GREEN)
refill(el[1], "{{Author 1}}, {{Author 2}}, {{Author 3}}, {{Author 4}}, {{Author 5}}", size=12, bold=True, color=GREEN)
refill(el[2], "Affiliation: {{Department, University, City, Country}}", size=10); refill(el[5], "*Correspondence:* {{corresponding author e-mail}}", size=10)
refill(el[9], "Rice varieties can be told apart from grain shape with high accuracy, but accuracy does not show when a model is guessing or how it treats a variety it has never seen. We built a system around ten shape measurements that classifies Jasmine and Gonen grains, explains each answer with SHAP, calibrates its confidence, and holds back through conformal prediction and an Isolation Forest. We used 18,185 grains and compared six models with cross-validation. All six gave about 98.9% accuracy, and XGBoost was kept. On 3,637 test grains it reached 98.98% accuracy, and 99.27% on the 98.4% of grains it chose to answer. We then gave it 6,000 grains from four varieties outside its training data. It named almost all of them as Jasmine or Gonen, including 98.5% of Basmati as Jasmine. A check based only on scale-free shape ratios flagged 94.7% of Basmati and 90.6% of Karacadag, but 3.1% of Arborio and no Ipsala. Enlarging the grains by 10%, as a closer camera would, lowered accuracy to 84.8%. A separate five-variety model that works from photos reached 97.87%. Rice classifiers should be tested on unseen varieties and on changes of scale, and not only on held-out grains of known varieties.", size=10).alignment = AL.JUSTIFY
refill(el[11], "**Keywords:** Rice variety classification; Calibration; Conformal prediction; Out-of-distribution detection; Explainable AI; Machine learning", size=10)
drop = [el[3], el[4], el[10]] + el[13:79]
for e in drop: body.remove(e)
final = body.sectPr
for x in final.findall(qn("w:titlePg")): final.remove(x)
SECT2 = copy.deepcopy(final); SECT1 = copy.deepcopy(final); c = SECT1.find(qn("w:cols")); [c.remove(x) for x in list(c)]; [c.attrib.pop(a) for a in list(c.attrib)]; c.set(qn("w:space"), "720")
def add(e): body.insert(list(body).index(body.sectPr), e)
def H(t, plain=False):
    e = copy.deepcopy(h_plain if plain else h_num); add(e); ref = e.find(qn("w:r")).find(qn("w:rPr")); ref = copy.deepcopy(ref); [e.remove(x) for x in list(e) if not x.tag.endswith("}pPr")]
    r = OxmlElement("w:r"); r.append(ref); tt = OxmlElement("w:t"); tt.text = t; r.append(tt); e.append(r); p = Paragraph(e, d._body); p.paragraph_format.keep_with_next = True; p.alignment = AL.LEFT
def h2(t): p = k.p(f"**{t}**", align=AL.LEFT, after=4); k.fmt(p, before=6, after=4, keep=True)
def brk(sect):
    p = d.add_paragraph(); k.fmt(p, after=0, line=1.0); p._p.get_or_add_pPr().append(copy.deepcopy(sect)); r = p._p.get_or_add_pPr(); p.paragraph_format.line_spacing = Pt(2)
def wide(fn): brk(SECT2); k.w = 6.27; fn(); k.w = 2.95; brk(SECT1)

H("Introduction")
k.p("The price of rice depends on its variety, and many varieties look alike after milling. Checking grains by eye is slow and depends on the person. Image processing offers another way: a grain is photographed, its shape is measured, and a model predicts the variety.")
k.p("This approach already gives high accuracy. The usual study trains a model on some varieties and tests it on other grains of the same varieties. In real use, three more questions matter. Is the confidence value honest? Can the system hold back when a grain is doubtful? What happens when it meets a variety that was not in the training data? An ordinary classifier has to choose one of its known names, even for a grain it has never seen.")
k.p("This paper looks at those questions. We combine a standard classifier with four known tools: calibration, conformal prediction, outlier detection and SHAP explanations. We then test the whole system on held-out grains, on noisy and rescaled measurements, and on real grains from four unseen varieties. The methods are not new. The contribution is the combined evaluation, which shows where such a system can be trusted and where it cannot.")
H("Literature Review")
k.p("Cinar and Koklu [[cinar19]] classified 3,810 grains of two varieties from seven shape features and reached 93.02% with logistic regression. With 75,000 grains of five varieties, the same authors obtained 97.99% from twelve shape features and 99.91% after adding colour features [[cinar22]]. Deep learning has also been applied to these images [[koklu21]]. Roundness, compactness, aspect ratio and eccentricity were found among the most useful features [[cinar21]]. Suma et al. [[suma25]] reported 97.80% with K-nearest neighbours on thirteen shape features. Related methods were used for milled Thai rice [[sokudlor23]], weedy rice [[ruslan22]] and Ecuadorian varieties [[coronel26]]. Asif et al. [[asif25]] added LIME and SHAP explanations to a CNN.")
k.p("Outside agriculture, much work deals with model confidence. Modern neural networks are often over-confident [[guo17]]. Platt scaling [[platt]] and isotonic regression [[zadrozny]] can correct this and have been compared across many models [[niculescu]]. Conformal prediction returns a set of labels with a chosen coverage level [[vovk,angel]]. Isolation Forest [[liu08]] and confidence scores [[hendrycks]] are common ways to detect unusual inputs, and the quality of confidence values drops when the data change [[ovadia]].")
k.p("The abstracts of the rice studies above report accuracy on known varieties. None of them mentions a test on varieties left out of training or on a change of camera scale. We address this gap.")
H("Materials and Methods")
h2("3.1 Data")
k.p("Dataset D1 [[d1]] holds ten shape measurements for 18,185 grains: 9,985 Jasmine and 8,200 Gonen. The file gives the class only as 0 or 1. We matched the names by the class counts, and the grain shapes agree with this choice, since class 1 is the slender one (mean aspect ratio 2.93 against 2.20). Dataset D2 [[d2]] holds 75,000 single-grain photos of Arborio, Basmati, Ipsala, Jasmine and Karacadag. We drew 1,500 photos per variety at random.")
k.p("The D2 grains were separated from the background with Otsu's threshold [[otsu]], and the same ten features were computed from the outline: area, major and minor axis length, convex area, equivalent diameter, perimeter, eccentricity, extent, roundness and aspect ratio. The last four are ratios and do not depend on camera distance. No photo failed at this step.")
k.p("D1 had no missing values and no repeated rows. It was split, with equal class shares, into training (10,911 grains), Val-A (1,818), Val-B (1,819) and test (3,637) parts. The test part was not used for any design choice.")
h2("3.2 Classifier")
k.p("Six models were compared by 5-fold cross-validation on the training part: logistic regression, K-nearest neighbours [[knn]], support vector machine [[svm]], random forest [[rf]], XGBoost [[xgb]] and a small neural network. Scaling was fitted inside each fold. Random forest and XGBoost were tuned by a short random search. The work used scikit-learn [[sklearn]].")
h2("3.3 Trust steps")
k.p("*Calibration.* A Platt calibrator fitted on Val-A maps the raw probability *p* to a corrected value *q*:", after=2); k.eq("platt")
k.p("Quality was measured with the Brier score and the expected calibration error (ECE, ten bins).")
k.p("*Conformal prediction.* For each Val-B grain the score is one minus the calibrated probability of its true class. The limit *t* is the score level that covers 99% of these grains (α = 0.01). A new grain receives every class whose score is within the limit:", after=2); k.eq("set")
k.p("Here *t* = 0.719, so a grain receives both names when its Jasmine probability lies between 0.281 and 0.719.")
k.p("*Unfamiliar grains.* An Isolation Forest with 300 trees was fitted on the training part. Its limit is the 99th percentile of the Val-B scores. A second version uses only the four ratio features, together with its own logistic regression.")
k.p("*Decision.* A flagged grain, or an empty set, gives “Unknown”. A set with both classes gives “Needs Inspection”. A set with one class gives that name. SHAP values for trees [[shap17,shap20]] explain the classifier. Figure 1 shows the steps.")
wide(lambda: k.fig("fig_pipeline", "Steps of the system. The name in brackets is the part of the data used to set that step.", 5.6))
h2("3.4 Tests")
k.p("We ran four tests: (i) the held-out test part; (ii) random noise of 1–10% on all features; (iii) a change of camera scale from 0.90 to 1.10, where lengths are multiplied by *s*, areas by *s*² and ratios stay fixed; and (iv) all D2 grains, passed through the system without any change to its limits.")
k.p("In addition, a five-variety random forest was trained on D2 (4,500 training, 1,500 validation and 1,500 test grains). It answers “Not sure” below a confidence of 0.80. We also left out one variety at a time to see whether the model would refuse to name it.")
H("Results")
h2("4.1 Data and model comparison")
k.p("The two classes differ strongly (Figure 2). Mean grain width is 51.4 pixels for Jasmine and 70.0 for Gonen (Cohen's *d* = 4.60), while length is almost the same. Table 1 shows that the six models are within 0.1 points of each other, which is about the size of the variation between folds. XGBoost was kept for its ROC-AUC, its speed and its exact SHAP values.")
k.table("Cross-validation on the training part (mean ± SD)", ["Model", "Accuracy", "ROC-AUC"], [["XGBoost", "0.9885 ± 0.0007", "0.9992"], ["Random forest", "0.9886 ± 0.0016", "0.9991"], ["Neural network", "0.9894 ± 0.0005", "0.9991"], ["Logistic regression", "0.9885 ± 0.0015", "0.9986"], ["SVM", "0.9895 ± 0.0018", "0.9985"], ["KNN", "0.9888 ± 0.0014", "0.9975"]], [1.35, 1.35, .85])
wide(lambda: k.fig("fig_hist", "Distribution of the ten features for the two varieties in D1.", 5.2))
h2("4.2 Held-out test")
k.table("Results on 3,637 test grains", ["Measure", "Value"], [["Accuracy, all grains", "98.98%"], ["95% interval", "98.60–99.26%"], ["F1 / ROC-AUC", "0.9907 / 0.9987"], ["ECE, raw / calibrated", "0.0047 / 0.0033"], ["Brier, raw / calibrated", "0.00855 / 0.00851"], ["Conformal coverage", "99.29%"], ["Grains answered", "98.43%"], ["Accuracy, answered", "99.27%"]], [1.8, 1.5])
k.p("The model made 37 errors on the test part (Table 2, Figure 3). The system held back 57 grains, 24 for inspection and 33 as unknown, and 11 of the 37 errors were among them. The error rate was 19.3% in the held-back group and 0.73% in the rest. Calibration changed little, because the raw model was already well calibrated. Over 200 random splits of Val-B, the mean conformal coverage was 99.13% for a target of 99%.")
wide(lambda: k.fig("fig_test", "Test part of D1. (a) Confusion matrix with every grain answered. (b) Error rate among answered and held-back grains."))
h2("4.3 Unseen varieties")
k.p("Table 3 and Figure 4 give the main result of the paper. The system rarely answered “Unknown” for the four unseen varieties. Basmati was called Jasmine, and Arborio, Ipsala and Karacadag were called Gonen. Yet the Isolation Forest score itself separated three of the four from D1 with an AUROC of about 0.98. The limit, set from normal grains only, was too strict to use this information.")
k.p("The shape-only version was less accurate on D1 (95.6% on Val-B), but it flagged most Basmati and Karacadag grains. It missed Arborio and Ipsala. For D2 Jasmine, a known variety from a new image source, the share recognised as Jasmine was 80.3% with ten features and 99.7% with the shape-only classifier.")
wide(lambda: k.table("Answers for D2 grains (1,500 per variety). “Shape flag” is the share flagged by the shape-only check.", ["Variety", "Gonen", "Jasmine", "Needs Inspection", "Unknown", "AUROC", "Shape flag"], [["Basmati (unseen)", "0.3%", "98.5%", "0.4%", "0.8%", "0.978", "94.7%"], ["Arborio (unseen)", "95.3%", "2.2%", "2.5%", "0.0%", "0.856", "3.1%"], ["Ipsala (unseen)", "100.0%", "0.0%", "0.0%", "0.0%", "0.979", "0.0%"], ["Karacadag (unseen)", "92.1%", "0.6%", "2.3%", "5.1%", "0.980", "90.6%"], ["Jasmine (known)", "15.1%", "80.3%", "3.9%", "0.7%", "0.813", "2.9%"]], [1.6, .8, .8, 1.2, .8, .8, .9]) or k.fig("fig_unseen", "D2 grains. (a) Answers of the main system. (b) Share flagged as unfamiliar by each check."))
h2("4.4 Noise and scale")
k.p("Noise of up to 2% had no clear effect, and 10% noise lowered the Val-B accuracy from 98.46% to 93.62%. Scale did more harm (Figure 5). At *s* = 1.10 accuracy fell to 84.94% on Val-B and 84.77% on the test part, and only 0.19% of test grains were flagged as unknown. Logistic regression kept 92.58% on Val-B under the same change.")
wide(lambda: k.fig("fig_robust", "Val-B accuracy under (a) random noise and (b) a change of camera scale."))
h2("4.5 Which features matter")
k.p("Minor axis length (grain width) had the largest mean absolute SHAP value (3.99), followed by roundness (1.49), convex area (1.19) and area (0.81), as Figure 6 shows. Width alone gave 98.4% accuracy in cross-validation. Width and roundness together gave 98.82% with XGBoost, against 98.83% for all ten features.")
wide(lambda: k.fig("fig_shap", "SHAP values of 800 Val-B grains. Each dot is one grain.", 4.9))
h2("4.6 Five varieties from photos")
k.p("The five-variety model reached 97.87% accuracy on 1,500 test grains (95% interval 97.00–98.48%) and 99.30% on the 95.0% of grains it answered. With shape ratios alone, accuracy was 86.73%. Most errors were between Arborio and Karacadag and between Basmati and Jasmine (Figure 7a). When a variety was left out of training, the share of its grains that the model refused to name ranged from 99.3% for Ipsala to 0% for Arborio (Figure 7b).")
wide(lambda: k.fig("fig_five", "Five-variety model. (a) Test confusion matrix. (b) Share of grains refused when that variety was left out of training."))
H("Discussion")
k.p("On known varieties the system works well, and holding back removes some errors at a small cost. The five-variety result is close to the 97.99% [[cinar22]] and 97.80% [[suma25]] reported for shape features on the same image collection, although the samples and splits are different.")
k.p("The tests outside the training data tell another story. The conformal guarantee holds only when new grains come from the same source as the calibration grains, so it gives no protection against a new variety. The Isolation Forest could rank unfamiliar grains but did not flag them at the chosen limit. We did not adjust the limit after seeing D2, because that would have made the results look better than they are. In practice, a few labelled grains of other varieties should be used to set it.")
k.p("Whether a new variety is noticed depends on how close its shape is to a known one. Basmati is much more slender than Jasmine and is caught by its ratios. Arborio and Ipsala have proportions like Gonen and are not. Colour or texture may be needed for such cases.")
k.p("The scale test has a direct use. Pixel sizes are strong features only if the camera is fixed. A coin or ruler in the photo, or a model that relies more on ratios, would lower this risk. The results also show that the model with the best cross-validation score is not always the safest: logistic regression had the same accuracy and handled the scale change better.")
k.p("*Limitations.* D1 has only two varieties that are easy to separate, and its measuring method is not described. D1 and D2 are measured differently; for Jasmine, roundness differs most (Kolmogorov–Smirnov statistic 0.76), so part of the drop on D2 may come from the measurement. All photos have a plain dark background. Val-B served for setting limits and for some checks, so its values may be slightly optimistic. Phone photos and Bangladeshi varieties were not tested.")
H("Conclusions")
k.p("A shape-based classifier separated Jasmine from Gonen with 98.98% accuracy, and holding back 1.6% of the grains raised this to 99.27%. The same system gave confident wrong names to almost all grains of four unseen varieties and lost 14 points of accuracy when the scale changed by 10%. Shape ratios caught two of the four unseen varieties. We suggest that rice classification studies report results on left-out varieties and on scale changes along with accuracy. Future work will add phone photos of local varieties, a size reference in the image, and colour and texture features.")
for t, x in (("Acknowledgments", "{{Add names, or write: None.}}"), ("Funding", "{{Confirm: There are no sources of funding to declare.}}"), ("Author Contributions", "{{Example: Conceptualization, A.B.; methodology, A.B. and C.D.; software, …; writing, …. All authors have read and agreed to the published version of the manuscript.}}"), ("Conflict of Interest", "{{Confirm: The authors declare no conflict of interest.}}"),
             ("Data Availability Statement", "Both datasets are publicly available on Kaggle [[d1,d2]]. The code is available at {{GitHub link}}."), ("Ethics Statement", "Not applicable. The study used public data on rice grains and involved no people or animals."),
             ("AI Usage Declaration", "The authors used Claude (Anthropic) to help write and check code, organise results, and draft and edit the text. {{Confirm: The authors reviewed and edited the content and take full responsibility for it.}}")): H(t, True); k.p(x)
H("References", True); k.refs(size=8.5)
for e in tail: add(e)
for pPr in body.iter(qn("w:pPr")):
    order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "numPr", "pBdr", "shd", "tabs", "spacing", "ind", "contextualSpacing", "jc", "outlineLvl", "rPr", "sectPr"]
    ch = sorted(list(pPr), key=lambda e: order.index(e.tag.split("}")[1]) if e.tag.split("}")[1] in order else 9.5); [pPr.remove(e) for e in ch]; [pPr.append(e) for e in ch]
d.core_properties.author = ""; d.core_properties.title = "Rice Variety Classification That Knows When to Hold Back"
d.save(HERE / "RiceTrust_Journal_Manuscript_IRJIST.docx"); print("saved", len(k.cites), "refs", k.nt, "tables", k.nf, "figs")
