"""Builds RiceTrust_Project_Report.docx (full project report with complete code and outputs).
Needs: python-docx, pygments.   Run from the project root: python reports/journal/build_report.py"""
import json, re, base64, io, sys
from pathlib import Path
from docx import Document
from docx_kit import *
from docx.enum.section import WD_SECTION
ROOT = HERE.parents[1]
d = Document(); sec = d.sections[0]; sec.page_width, sec.page_height = Cm(21), Cm(29.7)
for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"): setattr(sec, m, Inches(1))
sec.header_distance = sec.footer_distance = Cm(1.2); k = Kit(d)
TITLE = "RiceTrust AI: Rice Variety Identification from Grain Shape with Explanation, Honest Confidence and the Option to Say “Not Sure”"
d.core_properties.title, d.core_properties.author, d.core_properties.subject = TITLE, "", "Project report"
st = d.styles
def sty(n, size, bold, before, after, color=GREEN, italic=False):
    s = st[n]; s.font.name, s.font.size, s.font.bold, s.font.italic = "Georgia", Pt(size), bold, italic; s.font.color.rgb = color; rf = s.element.get_or_add_rPr().get_or_add_rFonts()
    for a in list(rf.attrib): del rf.attrib[a]
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"): rf.set(qn(a), "Georgia")
    s.paragraph_format.space_before, s.paragraph_format.space_after = Pt(before), Pt(after)
    if n.startswith("Heading"): s.paragraph_format.keep_with_next = True
sty("Normal", 10, False, 0, 6, INK); sty("Heading 1", 15, True, 16, 6); sty("Heading 2", 11.5, True, 10, 4); sty("Heading 3", 10, True, 6, 3, INK); sty("Caption", 9, False, 2, 8, INK); sty("List Bullet", 10, False, 0, 3, INK); sty("List Number", 10, False, 0, 3, INK)
st["Heading 1"].element.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="4F6228"/></w:pBdr>'))
C_ = AL.CENTER

# ------------------------------------------------ cover
k.fmt(d.add_paragraph(), after=40); k.p("PROJECT REPORT", align=C_, size=11, color=GREEN, bold=True, after=14)
q = k.p("RiceTrust AI", align=C_, size=32, color=GREEN, bold=True, after=8); k.fmt(q, after=8, line=1.0)
q = k.p("Rice Variety Identification from Grain Shape with Explanation, Honest Confidence and the Option to Say “Not Sure”", align=C_, size=15, after=18); k.fmt(q, after=18, line=1.2)
q = d.add_paragraph(); q.add_run().add_picture(str(FIGS / "fig_samples.png"), width=Inches(5.6)); k.fmt(q, before=6, after=4, line=1.0, align=C_); q._p.xpath(".//wp:docPr")[0].set("descr", "Sample grain images of five rice varieties, with the detected outline below each one")
k.p("One grain of each variety from the image dataset, with the outline found by our code", align=C_, size=8.5, color=SEC, after=26)
k.p("**Submitted by**", align=C_, after=4)
for i in range(1, 6): k.p(f"{{{{Member {i} name}}}}  |  {{{{Student ID}}}}", align=C_, after=2)
k.p("", after=10)
for a in ("**Course:** {{course name and code}}", "**Supervisor:** {{instructor name and designation}}", "**Department:** {{department}}, {{university}}", "**Date:** December 2026"): k.p(a, align=C_, after=3)

# ------------------------------------------------ abstract
h = k.h("Abstract"); h.paragraph_format.page_break_before = True
k.p("Many rice varieties look almost the same, so a buyer often has to trust the label. A computer can separate varieties from grain shape with high accuracy, but high accuracy alone does not tell us when the computer is guessing. In this project we built RiceTrust AI, a system that names the variety of a rice grain and also explains the answer, gives a confidence value that can be trusted, and holds back when it is not sure. The main model uses ten shape measurements of 18,185 Jasmine and Gonen grains. We compared six machine learning models and kept XGBoost. On 3,637 test grains it was correct for 98.98% of them (F1 0.9907, ROC-AUC 0.9987). When the system was allowed to hold back 1.6% of the grains, accuracy on the rest rose to 99.27%. We then tested it on four varieties it had never seen. Here it failed in an important way: it called 98.5% of Basmati grains Jasmine. A second check that uses only shape ratios caught 94.7% of Basmati and 90.6% of Karacadag, but almost no Arborio or Ipsala. A 10% change in camera scale also cut accuracy to about 85%. A second model that reads photos and names five varieties reached 97.87% on 1,500 test grains. Our main message is simple: a rice classifier should be judged by how it behaves on hard and unknown grains, not only by its accuracy.")
k.p("**Keywords:** calibration; conformal prediction; explainable AI; machine learning; out-of-distribution detection; rice variety classification", after=6)
k.p("Table 1 gives the key numbers of the project.", after=2)
k.table("The project in numbers", ["What we measured", "Result"], [
    ["Main model, accuracy on 3,637 unseen test grains", "98.98% (95% interval 98.60 to 99.26)"],
    ["Accuracy when the system may hold back 1.6% of grains", "99.27% (95% interval 98.94 to 99.50)"],
    ["Five-variety photo model, accuracy on 1,500 test grains", "97.87% (95% interval 97.00 to 98.48)"],
    ["Five-variety model on the 95.0% of grains it answers", "99.30%"],
    ["Most useful single measurement", "Grain width (98.4% accuracy on its own)"],
    ["Biggest weakness 1: unseen Basmati called Jasmine", "98.5% of grains"],
    ["Biggest weakness 2: accuracy when the camera scale is 10% larger", "84.8% on test, 84.9% on validation"]], [3.4, 2.6])

for lv, bf, b_ in ((1, 4, True), (2, 0, False)):
    t_ = st.add_style(f"toc {lv}", 1, True) if f"toc {lv}" not in [x.name for x in st] else st[f"toc {lv}"]; t_.font.name, t_.font.size, t_.font.bold = "Georgia", Pt(8.8), b_; t_.paragraph_format.space_before, t_.paragraph_format.space_after, t_.paragraph_format.line_spacing = Pt(bf), Pt(1), 1.0; t_.paragraph_format.left_indent = Cm(.5 * (lv - 1)); t_.paragraph_format.tab_stops.add_tab_stop(Inches(6.27), 2, 1)
h = k.h("Contents"); q = d.add_paragraph(); field(q, 'TOC \\o "1-2" \\h \\z \\u'); h.style = st["Heading 1"]

# ------------------------------------------------ 1
h = k.h("1. Introduction"); h.paragraph_format.page_break_before = True
k.h("1.1 Background", 2)
k.p("Rice is sold under many variety names, and the name decides the price. Jasmine and Basmati, for example, are sold as special rice. Once the husk is removed, though, two varieties can look very close. Checking by hand is slow, and two people may not agree on the same grain.")
k.p("A camera and a computer can help. A photo of a grain can be turned into numbers such as its length, width, area and roundness, and a machine learning model can learn which numbers belong to which variety. This idea works well. Studies on rice images often report accuracy above 97% [[cinar22,suma25]].")
k.p("But a tool that people depend on needs more than a high score. Suppose the model has learned only Jasmine and Gonen, and someone gives it a Basmati grain. The model has no way to say “I do not know this one”. It will pick Jasmine or Gonen, perhaps with 99% confidence. This project is about that problem.")
k.h("1.2 Related work", 2)
k.p("**Rice classification.** Cinar and Koklu [[cinar19]] took images of 3,810 grains from two varieties, measured seven shape features and reached 93.02% with logistic regression. In later work they used 75,000 images of five varieties [[cinar22]]. With twelve shape features their best model, random forest, reached 97.99%. Adding colour features raised this to 99.91% with a neural network. The same group also tested deep learning on these images [[koklu21]] and studied which features matter most; roundness, compactness, aspect ratio and eccentricity were among the top ones [[cinar21]]. Suma et al. [[suma25]] used thirteen shape features on the same five varieties and found K-nearest neighbours best at 97.80%. Similar methods have been used for milled Thai rice [[sokudlor23]], for weedy rice seeds in Malaysia [[ruslan22]] and for three varieties from Ecuador [[coronel26]].")
k.p("**Explaining the answer.** Asif et al. [[asif25]] trained a CNN on the five varieties and used LIME and SHAP to show what the network looked at. SHAP [[shap17]] gives every feature a share of the credit for one prediction, and there is a fast exact version for tree models [[shap20]].")
k.p("**Knowing when the model is unsure.** Modern models are often more confident than they should be [[guo17]]. Calibration methods such as Platt scaling [[platt]] and isotonic regression [[zadrozny]] correct this, and they have been compared on many kinds of models [[niculescu]]. Conformal prediction [[vovk,angel]] goes further. It returns a set of possible classes and controls how often the true class is missing from the set. For inputs that do not belong to any known class, common tools are the Isolation Forest [[liu08]] and simple confidence scores [[hendrycks]]. Ovadia et al. [[ovadia]] showed that confidence values get worse when the new data differ from the training data.")
k.table("Rice studies closest to ours. Values and the last column are based on the abstracts.", ["Study", "Data", "Best result", "Unknown varieties tested?"], [
    ["Cinar and Koklu 2019 [[cinar19]]", "2 varieties, 3,810 grains, 7 shape features", "93.02% (logistic regression)", "Not mentioned"],
    ["Cinar and Koklu 2022 [[cinar22]]", "5 varieties, 75,000 grains, 12 shape features", "97.99% (random forest)", "Not mentioned"],
    ["Cinar and Koklu 2022 [[cinar22]]", "Same grains, 106 shape and colour features", "99.91% (neural network)", "Not mentioned"],
    ["Suma et al. 2025 [[suma25]]", "Same 5 varieties, 13 shape features", "97.80% (KNN)", "Not mentioned"],
    ["Our five-variety model", "Same 5 varieties, 7,500 grains, 10 shape features", "97.87% (random forest)", "Yes"],
    ["Our main system", "Jasmine and Gonen, 18,185 grains, 10 shape features", "98.98% (XGBoost)", "Yes"]], [1.7, 2.5, 1.7, 1.2], left=3)
k.h("1.3 What this project adds", 2)
k.p("In the rice studies we found, the main question is how accurate the model is. We ask what happens around that number. Our work has three parts:")
k.items(["One working system that joins classification, explanation, calibration, conformal prediction and a check for unfamiliar grains.",
         "A test on real grains from varieties the model never saw, with the failures reported openly.",
         "A test of what happens when measurements are noisy or the camera moves."], numbered=True)
k.p("Table 2 places our work next to the closest studies. We do not claim a new algorithm. Every method we use is known. What we add is the way they are put together for rice, and an honest check of where they stop working.")

# ------------------------------------------------ 2
k.h("2. Motivation")
k.p("Three things pushed us to do this project.")
k.p("**Wrong labels cost money.** If a cheaper rice is sold under a famous name, the buyer pays extra and the honest seller loses. A quick check with a camera could help shops, mills and buyers. Such a check is useful only if people can trust it.")
k.p("**A confident mistake is worse than no answer.** Say a tool is wrong on 1 grain in 100. If it gives no warning, the user cannot tell which one. If the tool says “please look at this one yourself”, a person can step in. We wanted a system that asks for help at the right time.")
k.p("**High accuracy can hide problems.** Early in the project we saw that six very different models all scored close to 98.9% on the Jasmine and Gonen data. One measurement alone, the width of the grain, gave 98.4%. So another tenth of a percent would teach us little. The better questions were: is the confidence value honest, what does the model do with rice it has never seen, and what if the photo is taken from a little further away?")

# ------------------------------------------------ 3
k.h("3. Objective")
k.p("**Main objective.** To build and test a system that names a rice variety from the shape of the grain, explains its answer, reports an honest confidence value, and holds back when the grain is doubtful or unfamiliar.")
k.p("**Specific objectives.** We turned the main objective into seven questions. Table 3 lists them, and Section 7 answers them one by one.", after=4)
k.table("Research questions and where they are answered", ["No.", "Question", "Section"], [
    ["RQ1", "Which machine learning model works best, and do the differences matter?", "7.1"],
    ["RQ2", "Can we trust the confidence value? Does calibration improve it?", "7.3"],
    ["RQ3", "Can the system hold back on doubtful grains and make fewer mistakes?", "7.4"],
    ["RQ4", "Does the system notice varieties it has never seen?", "7.5"],
    ["RQ5", "Which measurements decide the answer?", "7.6"],
    ["RQ6", "Does the answer stay the same with noise or a different camera distance?", "7.7"],
    ["RQ7", "How few measurements are enough?", "7.8"]], [.6, 4.8, .8], left=2)
k.p("We also set a practical goal: a user should be able to give a photo of rice grains and get back the variety, the confidence and some basic information (Section 7.9).")

# ------------------------------------------------ 4
k.h("4. Problem Statement")
k.p("We are given ten numbers that describe the shape of one rice grain. The system must return one of the four answers in Table 4:", after=4)
k.table("The four possible answers", ["Answer", "Meaning", "What the user should do"], [
    ["Jasmine", "The grain looks like Jasmine and the system is sure", "Accept"], ["Gonen", "The grain looks like Gonen and the system is sure", "Accept"],
    ["Needs Inspection", "Both varieties are still possible", "Look at the grain by hand"], ["Unknown", "The grain does not look like the training data", "Do not use the name"]], [1.3, 3.2, 1.8], left=3)
k.p("An ordinary classifier can give only the first two answers. That creates three problems. It must answer even when the grain is on the border. Its confidence value may not match how often it is right. And it will always give a known name to an unknown variety.")
k.p("**What we do not claim.** The data have no labels for mixing, freshness or quality, so the system does not detect adulterated or old rice. “Unknown” means only that the grain looks different from the training grains. We have no data for Bangladeshi varieties, so we make no claim about them.")

# ------------------------------------------------ 5
k.h("5. Methodology")
k.h("5.1 Overview", 2)
k.p("Figure 1 shows the whole system. A grain first passes a simple input check. XGBoost gives a raw probability, calibration corrects it, and conformal prediction turns it into a set of possible varieties. In parallel, an Isolation Forest checks whether the grain looks familiar. A short rule joins these results into the final answer, and SHAP explains it.")
k.fig("fig_pipeline", "How RiceTrust AI reaches an answer. The name in brackets is the part of the data used to set that step.")
k.h("5.2 Datasets", 2)
k.p("**D1, the main dataset** [[d1]], is a table of 18,185 grains. Each row has ten shape measurements and a class, 0 or 1. The file does not say which number is which variety. The dataset lists 9,985 Jasmine and 8,200 Gonen grains, and these are exactly the counts of class 1 and class 0, so we took 1 as Jasmine and 0 as Gonen. The shapes agree with this. Class 1 grains are slender (average length-to-width ratio 2.93) like the Jasmine grains in the second dataset (median 3.09), while class 0 grains are rounder (2.20). How the grains were photographed and measured is not described.")
k.p("**D2, the image dataset** [[d2]], has 75,000 photos of single grains from five varieties: Arborio, Basmati, Ipsala, Jasmine and Karacadag. We picked 1,500 photos per variety at random, 7,500 in total. D2 has two uses here. It gives us four varieties that the main model never saw, and it trains the five-variety photo model.")
k.h("5.3 Measuring a grain from a photo", 2)
k.p("We measured the D2 grains with OpenCV. The photo is made grey, Otsu's method [[otsu]] separates the bright grain from the dark background, and the largest outline is taken as the grain. From this outline we compute the same ten measurements that D1 has (Table 5). All 7,500 photos were measured without a failure. Figure 2 shows one example per variety.")
k.fig("fig_samples", "One grain of each D2 variety (top) and the outline found by our code in green (bottom).", 5.6)
k.table("The ten measurements. Names are kept as in the D1 file, including the spelling “AspectRation”.", ["Feature", "Meaning", "Type"], [
    ["Area", "Number of pixels inside the grain (*A*)", "Size"], ["MajorAxisLength", "Length of the grain (*a*)", "Size"], ["MinorAxisLength", "Width of the grain (*b*)", "Size"],
    ["ConvexArea", "Area of the tightest outward-curved outline around the grain", "Size"], ["EquivDiameter", "Diameter of a circle with the same area", "Size"], ["Perimeter", "Length of the outline (*P*)", "Size"],
    ["Eccentricity", "0 for a circle, close to 1 for a long thin grain", "Ratio"], ["Extent", "Area divided by the area of the surrounding box", "Ratio"], ["Roundness", "1 for a perfect circle, smaller for long grains", "Ratio"], ["AspectRation", "Length divided by width", "Ratio"]], [1.5, 4, .8], left=2)
k.p("Three of the ratio features are worked out as follows:", after=2); k.eq("shape")
k.p("The six size features change when the camera moves closer or further away. The four ratio features do not. This difference becomes important in Sections 7.5 and 7.7.")
k.h("5.4 Splitting the data", 2)
k.p("We removed the `id` column, checked for repeated rows (there were none) and split D1 into four parts (Table 6). Each part keeps the same share of the two classes. The random seed was fixed at 42 so that anyone can repeat the work.", after=4)
k.table("How D1 was split and what each part was used for", ["Part", "Grains", "Share", "Used for"], [
    ["Train", "10,911", "60%", "Training and comparing models with 5-fold cross-validation"], ["Val-A", "1,818", "10%", "Fitting the calibration step"],
    ["Val-B", "1,819", "10%", "Choosing the calibration method, setting the conformal and Isolation Forest limits, robustness tests"], ["Test", "3,637", "20%", "Final check only, after everything was fixed"]], [.8, .8, .7, 4], left=[0, 3])
k.p("The test part was kept away from every design choice. After the final run we loaded the same saved model once more, only to draw the confusion matrix in Figure 8. It gave the same accuracy, and nothing was changed.")
k.h("5.5 Models compared", 2)
k.p("We compared six common models: logistic regression, K-nearest neighbours [[knn]], support vector machine [[svm]], random forest [[rf]], XGBoost [[xgb]] and a small neural network (MLP). All of them ran on scaled features. The scaling was learned inside each fold so that no information leaked from the held-out grains. Random forest and XGBoost were also tuned with a short random search on the training part. Table 7 gives the settings. We used scikit-learn [[sklearn]] for everything except XGBoost.", after=4)
k.table("Model settings", ["Model", "Main settings"], [["Logistic regression", "default strength, up to 2,000 steps"], ["K-nearest neighbours", "15 neighbours"], ["Support vector machine", "RBF kernel, default settings"],
    ["Random forest", "400 trees, maximum depth 12, at least 1 grain per leaf (tuned)"], ["XGBoost", "150 trees, maximum depth 4, learning rate 0.1, 80% of rows per tree (tuned)"], ["Neural network", "two hidden layers with 32 and 16 units"]], [1.7, 4.5], left=2)
k.h("5.6 Making the confidence honest: calibration", 2)
k.p("If a model says “90% Jasmine” for 100 grains, about 90 of them should really be Jasmine. Calibration adjusts the probabilities to bring them closer to this. We tried Platt scaling and isotonic regression. Platt scaling fits two numbers, *w* and *c*, on Val-A and turns the raw probability *p* into a corrected one, *q*:", after=2); k.eq("platt")
k.p("We measured quality with the Brier score and the expected calibration error (ECE). For both, lower is better:", after=2); k.eq("brier"); k.eq("ece")
k.p("Here *y* is 1 for Jasmine and 0 for Gonen. For ECE the grains are put into *K* = 10 groups by their probability. In each group we compare the real share of Jasmine with the average predicted probability.")
k.h("5.7 Holding back on doubtful grains: conformal prediction", 2)
k.p("Conformal prediction gives a set of possible varieties in place of one forced answer. For each Val-B grain we compute how badly the model did on the true class:", after=2); k.eq("conf")
k.p("We then find a limit *t* such that about 99% of Val-B grains have a score no larger than *t*. This matches an error level of α = 0.01. For a new grain, every class with a score within the limit enters the set:", after=2); k.eq("set")
k.p("If new grains come from the same source as Val-B, the true variety is inside the set at least 99% of the time on average. In our system *t* = 0.719. This has a plain meaning: a grain gets both names, and is sent for inspection, when its Jasmine probability lies between 0.281 and 0.719.")
k.h("5.8 Noticing unfamiliar grains: Isolation Forest", 2)
k.p("An Isolation Forest [[liu08]] splits the data at random again and again. Unusual points are separated after only a few splits, so they get a high score. We trained 300 trees on the training part and set the limit at the 99th percentile of the Val-B scores. By design, about 1% of normal grains will be flagged by mistake.")
k.p("We also built a second version that uses only the four ratio features. It has its own logistic regression and its own Isolation Forest. The app shows it as an extra “shape check”.")
k.h("5.9 The final decision", 2)
k.p("The rule is checked in this order, and the first match gives the answer:", after=3)
k.items(["If the Isolation Forest flags the grain, answer **Unknown**.", "If the conformal set is empty, answer **Unknown**.", "If the set holds both varieties, answer **Needs Inspection**.", "If the set holds one variety, answer with that name."], numbered=True)
k.p("With α = 0.01 an empty set never happens, because *t* is above 0.5. The second step is kept for safety in case someone changes α.")
k.h("5.10 Explaining the answer: SHAP", 2)
k.p("SHAP [[shap17]] shares out the prediction among the features. A positive value pushes the answer towards Jasmine and a negative value towards Gonen. We used the version made for tree models [[shap20]]. SHAP tells us what the model used. It does not prove that a feature causes the variety.")
k.h("5.11 Stress tests", 2)
k.p("We changed the measurements in two ways. First, we added random noise of 1%, 2%, 5% and 10% to every feature. Second, we copied the effect of moving the camera: lengths were multiplied by a factor *s*, areas by *s*², and ratios were left alone, for *s* from 0.90 to 1.10. Besides accuracy we report how many answers changed:", after=2); k.eq("flip")
k.h("5.12 The five-variety photo model", 2)
k.p("The main system knows only two varieties. To make a tool that takes a photo and gives a name, we trained a second model on the 7,500 D2 grains (4,500 for training, 1,500 for validation, 1,500 for testing). It is a random forest with 300 trees. It answers “Not sure” when its confidence is below 0.80 and “Unknown” when its own Isolation Forest flags the grain. Both limits came from the validation part. In a photo with many grains, the code finds each grain, skips shapes that look like two touching grains, and names every remaining grain. The photo gets a name only if at least 60% of its grains were answered and at least 80% of those agree.")
k.h("5.13 Tools", 2)
k.p("The work was done in Python 3.12 with scikit-learn 1.9.1, XGBoost 3.4.1, SHAP 0.54.1, OpenCV 5.0, pandas 3.1.0 and NumPy 2.5.4, on a normal Windows 11 laptop without a graphics card. The app uses Streamlit 1.66.1. Training the final XGBoost model takes under one second.")

# ------------------------------------------------ 6
k.h("6. Data Analysis Report (EDA)")
k.p("Before training anything we studied D1 to see how clean it is and how different the two varieties are.")
k.h("6.1 Data quality", 2)
k.table("Quality checks on D1", ["Check", "Result", "Check", "Result"], [["Rows and columns", "18,185 × 12", "Repeated rows (without id)", "0"], ["Missing values", "0", "Area of zero or less", "0"], ["Negative values in any feature", "0", "Eccentricity outside 0 to 1", "0"]], [2.1, 1.1, 2.1, .9])
k.p("Table 8 shows that the data are clean, so no rows were removed or filled in. Real photos from a market would not be this tidy.")
k.h("6.2 Summary of the measurements", 2)
k.table("Summary of the ten features over all 18,185 grains (sizes in pixels)", ["Feature", "Mean", "Std", "Min", "25%", "Median", "75%", "Max"], [
    ["Area", "7036.5", "1467.2", "2522", "5962", "6660", "8423", "10210"], ["MajorAxisLength", "151.68", "12.38", "74.13", "145.68", "153.88", "160.06", "183.21"], ["MinorAxisLength", "59.81", "10.06", "34.41", "51.39", "55.72", "70.16", "82.55"],
    ["Eccentricity", "0.915", "0.031", "0.677", "0.892", "0.923", "0.941", "0.967"], ["ConvexArea", "7225.8", "1502.0", "2579", "6125", "6843", "8645", "11008"], ["EquivDiameter", "94.13", "9.91", "56.67", "87.13", "92.09", "103.56", "114.02"],
    ["Extent", "0.617", "0.104", "0.383", "0.539", "0.601", "0.696", "0.887"], ["Perimeter", "351.61", "29.50", "197.02", "333.99", "353.09", "373.00", "508.51"], ["Roundness", "0.708", "0.067", "0.175", "0.651", "0.702", "0.769", "0.905"], ["AspectRation", "2.599", "0.435", "1.358", "2.209", "2.603", "2.964", "3.912"]], [1.7, 1, 1, .9, .9, .9, .9, .9])
k.p("Table 9 gives the range of every feature. With the usual box-plot rule (more than 1.5 times the middle range away), the features with the most outliers are MajorAxisLength (2.96% of grains) and Perimeter (1.73%). Eccentricity has 0.75%, and every other feature has less than 0.1%. We kept all of these grains because nothing shows that they are errors.")
k.h("6.3 Class balance and class separation", 2)
k.p("Jasmine makes up 54.9% of the grains and Gonen 45.1% (Figure 3a). This is a mild difference, so we did not resample. We kept the same shares in every split and report F1 along with accuracy.")
k.fig("fig_classes", "(a) Number of grains per class. (b) How far apart the two classes are for each feature. A larger value means the feature separates the classes better.")
k.table("Average value of each feature for the two varieties (± standard deviation)", ["Feature", "Jasmine", "Gonen", "Cohen's d"], [
    ["Area", "5950.8 ± 731.3", "8358.5 ± 969.2", "−2.80"], ["MajorAxisLength", "150.02 ± 13.41", "153.70 ± 10.65", "−0.30"], ["MinorAxisLength", "51.44 ± 3.59", "70.00 ± 4.44", "**−4.60**"], ["Eccentricity", "0.937 ± 0.018", "0.889 ± 0.019", "2.57"], ["ConvexArea", "6117.6 ± 750.0", "8575.3 ± 1000.7", "−2.78"],
    ["EquivDiameter", "86.87 ± 5.55", "102.98 ± 6.13", "−2.76"], ["Extent", "0.588 ± 0.114", "0.652 ± 0.079", "−0.65"], ["Perimeter", "337.35 ± 26.12", "368.97 ± 23.46", "−1.27"], ["Roundness", "0.657 ± 0.043", "0.770 ± 0.028", "−3.07"], ["AspectRation", "2.927 ± 0.299", "2.200 ± 0.142", "3.11"]], [1.7, 1.7, 1.7, 1])
k.p("Table 10 compares the two varieties. Cohen's *d* is the gap between the two averages divided by the typical spread. A value of 0.8 is already called large. Seven of our ten features are above 2.5, so this is an easy pair to separate. The two varieties have almost the same length, but Jasmine is much narrower: 51 pixels against 70.")
k.h("6.4 Distributions", 2)
k.fig("fig_hist", "Distribution of each feature for the two varieties. The less the colours overlap, the more useful the feature.")
k.p("Figure 4 tells the same story. MinorAxisLength, Roundness and AspectRation hardly overlap. MajorAxisLength overlaps almost completely. The size features (Area, ConvexArea, EquivDiameter) overlap in the middle, and that is where the difficult grains sit.")
k.h("6.5 Relations between features", 2)
k.fig("fig_corr", "Correlation between the ten features. Orange means the two rise together, blue means one falls as the other rises.", 4.5)
k.p("Several features say nearly the same thing (Figure 5). Area and ConvexArea have a correlation of 0.999, and Area and EquivDiameter 0.998. AspectRation is tied to Eccentricity (0.95) and to Roundness (−0.95). So the ten features really carry about three kinds of information: size, slenderness and how the grain fills its box. We expected a few features to be enough, and Section 7.8 confirms it.")
k.fig("fig_scatter", "Two features already separate most grains. A random sample of 4,000 grains is shown.", 4.1)
k.p("Figure 6 uses only width and roundness. The two groups form separate clouds that meet around a width of 58 to 62 pixels.")
k.h("6.6 Is the image dataset measured in the same way?", 2)
k.p("Jasmine is in both datasets, so we can compare them. If the two were measured alike, the values should match.", after=4)
k.table("Jasmine grains in D1 and D2 (medians). KS is 0 when two distributions are the same and 1 when they do not overlap.", ["Feature", "D1", "D2", "D2 / D1", "KS"], [
    ["Area", "6064", "5401", "0.89", "0.39"], ["MajorAxisLength", "152.10", "148.40", "0.98", "0.21"], ["MinorAxisLength", "51.76", "48.25", "0.93", "0.39"], ["Eccentricity", "0.940", "0.946", "1.01", "0.26"], ["ConvexArea", "6230", "5559.5", "0.89", "0.38"],
    ["EquivDiameter", "87.87", "82.93", "0.94", "0.39"], ["Extent", "0.557", "0.561", "1.01", "0.04"], ["Perimeter", "341.40", "344.49", "1.01", "0.22"], ["Roundness", "0.655", "0.577", "0.88", "**0.76**"], ["AspectRation", "2.935", "3.088", "1.05", "0.26"]], [1.7, 1, 1, 1, .8])
k.p("Table 11 shows that they are close but not equal. Roundness differs most, probably because the outline length is computed in a different way. We must remember this when we read the D2 results: part of any drop may come from the measuring method and not from the rice.")
k.h("6.7 What we learned from the data", 2)
k.items(["The data are clean and nearly balanced, so accuracy is a fair first measure.", "Grain width is by far the strongest feature.", "Many features repeat each other, so SHAP may give zero credit to some useful ones.", "The task is easy, so accuracy alone cannot show which system is better.", "D1 and D2 are measured a little differently, so results across them need care."])

# ------------------------------------------------ 7
k.h("7. Results and Discussion")
k.h("7.1 Which model is best? (RQ1)", 2)
k.table("Six models on the training part, 5-fold cross-validation (mean ± standard deviation)", ["Model", "Accuracy", "F1", "ROC-AUC", "Time per fold (s)"], [
    ["XGBoost (chosen)", "0.9885 ± 0.0007", "0.9895 ± 0.0006", "**0.9992** ± 0.0002", "0.67"], ["Random forest", "0.9886 ± 0.0016", "0.9897 ± 0.0014", "0.9991 ± 0.0002", "2.88"], ["Neural network (MLP)", "0.9894 ± 0.0005", "0.9903 ± 0.0005", "0.9991 ± 0.0003", "4.29"],
    ["Logistic regression", "0.9885 ± 0.0015", "0.9896 ± 0.0013", "0.9986 ± 0.0005", "0.05"], ["Support vector machine", "**0.9895** ± 0.0018", "**0.9904** ± 0.0016", "0.9985 ± 0.0007", "1.25"], ["K-nearest neighbours", "0.9888 ± 0.0014", "0.9898 ± 0.0013", "0.9975 ± 0.0010", "0.16"]], [1.7, 1.5, 1.5, 1.5, 1.1], boldrows=(0,))
k.fig("fig_models", "Cross-validation results of the six models. The bars show one standard deviation. Note the narrow scale.")
k.p("All six models fall between 98.85% and 98.95% (Table 12 and Figure 7). The gap of 0.1 points is about the same size as the normal change from fold to fold, so **there is no clear winner**. We chose XGBoost because it had the best ROC-AUC, trains fast and works with exact SHAP values. A simple logistic regression would have been a fair choice too, and Section 7.7 shows that it is even safer in one situation.")
k.h("7.2 Final test", 2)
k.p("With every setting fixed, we ran the system on the 3,637 test grains.", after=4)
k.table("Final results on the D1 test part", ["Measure", "Value"], [["Accuracy, every grain answered", "**98.98%** (3,600 of 3,637)"], ["F1 / ROC-AUC", "0.9907 / 0.9987"], ["Jasmine: precision / recall", "98.95% / 99.20%"], ["Gonen: precision / recall", "99.02% / 98.72%"], ["Brier score, before and after calibration", "0.00855 → 0.00851"], ["ECE, before and after calibration", "0.0047 → 0.0033"],
    ["Conformal coverage (target 99%)", "99.29%"], ["Grains answered with a name", "98.43% (3,580)"], ["Accuracy on answered grains", "**99.27%**"], ["Needs Inspection / Unknown", "24 / 33 grains"]], [3.2, 3])
k.fig("fig_test", "Test results. (a) Confusion matrix when every grain is answered. (b) Error rate among grains the system answered and among grains it held back.")
k.p("Table 13 gives the main numbers. The model made 37 mistakes: 21 Gonen grains were called Jasmine and 16 Jasmine grains were called Gonen. Figure 8b shows that holding back is useful. The system held back only 57 grains, but 11 of the 37 mistakes were among them. The error rate in that small group is 19.3%, against 0.73% in the rest. The system is doubtful about the right grains. Still, 26 mistakes got through with a confident answer.")
k.h("7.3 Is the confidence honest? (RQ2)", 2)
k.table("Calibration on Val-B (lower is better)", ["Method", "Brier score", "ECE"], [["Raw XGBoost", "0.01091", "0.00818"], ["Platt scaling (chosen)", "**0.01057**", "0.00705"], ["Isotonic regression", "0.01128", "**0.00664**"]], [2.4, 1.6, 1.6])
k.fig("fig_reliability", "Validation results. (a) Predicted probability against the real share of Jasmine. (b) Error rate as the system answers fewer grains.")
k.p("The raw model was already quite honest, and calibration gave only a small gain (Table 14). Isotonic regression had a slightly lower ECE but a worse Brier score, so we kept Platt scaling. In Figure 9a the points in the middle jump around the ideal line. The reason is that very few grains are there. Only 53 of the 1,819 grains got a probability between 0.1 and 0.9, so each middle point rests on a handful of grains. We cannot say much about calibration in that zone.")
k.p("Those 53 grains hold 20 of the 28 validation mistakes. This is why holding back works. As Figure 9b shows, the error falls from 1.54% to 0.23% if the system answers about 96% of the grains.")
k.h("7.4 Holding back on doubtful grains (RQ3)", 2)
k.p("We split Val-B in half at random 200 times. One half set the limit and the other half checked it.", after=4)
k.table("Conformal prediction over 200 random splits of Val-B", ["α", "Target", "Average coverage", "Lowest coverage", "Both varieties", "Empty set"], [["0.01 (chosen)", "99%", "99.13%", "97.91%", "1.29%", "0%"], ["0.05", "95%", "95.08%", "91.76%", "0%", "4.69%"], ["0.10", "90%", "90.09%", "85.71%", "0%", "9.76%"]], [1.3, .8, 1.4, 1.4, 1.2, 1])
k.p("In Table 15 the average coverage matches the target in all three rows, so the method works as promised. The promise holds on average, not for every split: the lowest single split at α = 0.10 reached only 85.7%.")
k.p("The table also explains our choice of α. At 0.05 and 0.10 the limit is so tight that border grains get an empty set. They would be called Unknown when the real problem is that both names fit. At 0.01 these grains get both names and go to inspection, which makes more sense to a user.")
k.h("7.5 Does it notice varieties it has never seen? (RQ4)", 2)
k.p("This is the most important test in the project. We first tried made-up strange grains. When all features were made 1.5 times larger, the Isolation Forest flagged 59.7% of them. When the features were shuffled between grains, it flagged none. Then we gave the system real grains from D2.", after=4)
k.table("Answers of the main system on 1,500 grains of each D2 variety. AUROC shows how well the score could separate them from D1 grains (1 is perfect).", ["Variety", "Gonen", "Jasmine", "Needs Insp.", "Unknown", "AUROC"], [["Basmati (never seen)", "0.3%", "**98.5%**", "0.4%", "0.8%", "0.978"], ["Arborio (never seen)", "**95.3%**", "2.2%", "2.5%", "0.0%", "0.856"], ["Ipsala (never seen)", "**100.0%**", "0.0%", "0.0%", "0.0%", "0.979"], ["Karacadag (never seen)", "**92.1%**", "0.6%", "2.3%", "5.1%", "0.980"], ["Jasmine (known, new photos)", "15.1%", "**80.3%**", "3.9%", "0.7%", "0.813"]], [2.2, .9, .9, 1, .9, .9])
k.fig("fig_unseen", "Results on D2. (a) What the main system answered. (b) Share of grains flagged as unfamiliar by the ten-feature check and by the shape-only check.")
k.p("**The main system does not do what we hoped.** Table 16 and Figure 10a show that it almost never says Unknown for a new variety. Long thin Basmati becomes Jasmine, and the three rounder varieties become Gonen. The conformal step does not help either, because its promise covers only grains from the same source as the training data.")
k.p("The AUROC values make this more interesting. For three of the four new varieties they are close to 0.98. So the Isolation Forest score *does* see that these grains are different, but our limit was too strict to act on it. We set the limit using normal grains only. We did not lower it after seeing these results, because tuning on the test varieties would make the numbers look better than they really are.")
k.p("**The shape-only check helps for some varieties.** It uses only the four ratio features and loses some accuracy on D1 (95.6% on Val-B), but it flags 94.7% of Basmati and 90.6% of Karacadag (Figure 10b). It also recognises D2 Jasmine as Jasmine 99.7% of the time, against 80.3% for the main system, because it does not depend on size in pixels. It still misses Arborio (3.1%) and Ipsala (0%), which have proportions close to Gonen. Shape ratios cannot separate grains that have the same shape.")
k.h("7.6 Which measurements decide? (RQ5)", 2)
k.fig("fig_shap", "SHAP values for 800 validation grains. Each dot is one grain. Orange means a high value of the feature.", 5.4)
k.p("In Figure 11 grain width is the strongest feature by a wide margin, with an average SHAP value of 3.99. Roundness (1.49), ConvexArea (1.19) and Area (0.81) follow. A narrow grain pushes the answer towards Jasmine and a wide one towards Gonen, which fits what we saw in the data. EquivDiameter and AspectRation got zero. They are not useless; the model simply did not need them, since other features carry the same information.")
k.fig("fig_shap_local", "Why the model decided as it did for two validation grains. Orange bars push towards Jasmine, blue bars towards Gonen.")
k.p("Figure 12a shows a Jasmine grain that was called Gonen. Its width of 59.5 pixels lies between the two varieties, and most other features pointed to Gonen. This is a hard grain, not a fault in the code. In Figure 12b the pushes almost cancel out, and the probability is 0.522. The system sends such a grain for inspection. Area and ConvexArea pull in opposite directions here although they are nearly the same measurement. With such closely tied features, single SHAP values should be read with care.")
k.h("7.7 Noise and camera distance (RQ6)", 2)
k.table("Stress tests of the final XGBoost model", ["Change", "Val-B accuracy", "Val-B answers changed", "Test accuracy", "Test answers changed"], [["None", "98.46%", "0%", "98.98%", "0%"], ["Noise 1%", "98.68%", "0.66%", "99.01%", "0.25%"], ["Noise 2%", "98.90%", "0.66%", "98.82%", "0.49%"], ["Noise 5%", "97.97%", "1.81%", "97.66%", "1.87%"], ["Noise 10%", "93.62%", "6.60%", "93.37%", "6.38%"],
    ["Scale 0.90", "93.02%", "7.09%", "94.45%", "5.42%"], ["Scale 0.95", "97.36%", "2.20%", "not run", "not run"], ["Scale 1.05", "95.82%", "3.74%", "not run", "not run"], ["Scale 1.10", "**84.94%**", "14.84%", "**84.77%**", "15.15%"]], [1, 1.2, 1.5, 1.2, 1.5])
k.fig("fig_robust", "Accuracy on Val-B under (a) random noise and (b) a change of camera scale.")
k.p("Table 17 and Figure 13 show the results. Small random noise does no harm. Up to 2% the accuracy stays about the same; the tiny rises in the table are chance. Camera distance is a different matter. If the grains look only 10% larger, accuracy drops to about 85%. The model has learned the width in pixels, and a Jasmine grain seen from closer looks as wide as a Gonen grain.")
k.p("The safety steps do not catch this. At scale 1.10 only 0.19% of the test grains were called Unknown, even fewer than before the change. So the camera distance must be fixed, or a coin or ruler must be placed in the photo to correct the scale.")
k.p("Logistic regression held up better, with 92.6% at scale 1.10. Since both models have the same accuracy on normal data, the simpler one may be the better choice when the camera cannot be fixed. A plain accuracy table would never have shown this.")
k.h("7.8 How few measurements are enough? (RQ7)", 2)
k.fig("fig_subsets", "Accuracy as features are added in the order of their SHAP importance (5-fold cross-validation on the training part).", 4.2)
k.p("Figure 14 shows the result. Width alone gives 98.41% with logistic regression and 98.37% with XGBoost. Adding roundness brings XGBoost to 98.82%, the same as with all ten features (98.83%). So a very simple device that measures only width and roundness would lose almost nothing on this pair of varieties. The order of the features came from Val-B grains, so this result is a guide and not a final proof.")
k.h("7.9 From a photo to a name: the five-variety model", 2)
k.p("In 5-fold cross-validation K-nearest neighbours reached 97.20%, random forest 97.16%, XGBoost 96.96% and logistic regression 96.51%. Again the top models are too close to call. We used random forest because it needs no scaling and gives probabilities directly.", after=4)
k.table("Five-variety model on 1,500 test grains", ["Version", "Accuracy, all grains", "Grains answered", "Accuracy, answered grains"], [["Ten features", "**97.87%**", "95.0%", "**99.30%**"], ["Shape ratios only", "86.73%", "71.1%", "95.03%"]], [1.6, 1.6, 1.4, 1.9])
k.fig("fig_five", "Five-variety model. (a) Confusion matrix on the test grains. (b) How often the system refused to name a variety that was left out of training.")
k.p("Table 18 gives the test result. Most mistakes (Figure 15a) are between Arborio and Karacadag (19 grains), which are both short and round, and between Basmati and Jasmine (11 grains), which are both long and thin. The result is close to the 97.99% [[cinar22]] and 97.80% [[suma25]] reported by others with shape features on the same collection. The numbers cannot be compared exactly, since we used 7,500 of the 75,000 photos and a different split.")
k.p("We also left out one variety at a time and trained on the other four (Figure 15b). The system refused to name 99.3% of the Ipsala grains and 82.0% of the Basmati grains, but only 24.3% of Karacadag. It gave a wrong name to every Arborio grain. This supports the finding of Section 7.5: whether an unknown rice is noticed depends on how much it looks like a known one.")
k.fig("fig_photo", "The photo tool from Notebook 13. (a) A photo made from six Basmati test grains. (b) A photo with touching grains; the merged pair on the left has no outline because the code skipped it.", 5.4)
k.p("Finally we made one test photo per variety from six held-out grains each. All five photos got the right name, with an average confidence between 0.92 and 1.00. In a separate photo with touching grains, one merged pair was found and skipped (Figure 16). These photos were built from dataset images with a black background. We have not yet tested photos taken with a phone, so we make no claim about them.")
k.h("7.10 The app", 2)
k.p("We put the system into a small web app with six pages: Home, Predict, Batch CSV, Results, Robustness Lab and Photo Analyzer. A user can type in measurements, upload a CSV file or upload a photo (Figure 17). All 20 automatic tests of the code and the app pass.")
k.fig("fig_app", "The app. Top left: home page. Top right: a normal Jasmine grain. Bottom left: a Basmati grain that the main model calls Jasmine, with a warning from the shape check. Bottom right: the Robustness Lab at camera scale 1.10.")
k.h("7.11 Limitations", 2)
k.items(["**Unknown varieties are often missed.** The main system named almost all grains of four new varieties as Jasmine or Gonen.", "**The camera distance matters.** A 10% change in scale cuts accuracy to about 85%, and the system gives no warning.", "**The main dataset is easy.** It has two varieties with clearly different widths. High accuracy here does not mean high accuracy on a harder pair.",
    "**D1 is not fully described.** We do not know how the grains were measured, and we worked out the class names from the counts and the shapes.", "**The two datasets are measured differently.** Some of the drop on D2 comes from this.", "**Clean images only.** All photos have one background and no shadows. Real photos will be harder.", "**One validation part has several jobs.** Val-B set the limits and was also used for some of the reported checks, so those values may be slightly too good. The test values do not have this problem.", "**No local rice.** Bangladeshi varieties are not in the data."])

# ------------------------------------------------ 8
k.h("8. Conclusion")
k.p("We built a system that names rice varieties from the shape of the grain and tested how far it can be trusted. It is accurate: 98.98% on two varieties, and 97.87% on five varieties measured from photos. Holding back a few doubtful grains raised these values to 99.27% and 99.30%.")
k.p("The more useful lessons came from the harder tests:", after=3)
k.items(["The choice of model hardly matters on this data. Six models gave the same accuracy, and grain width alone gave 98.4%.", "Calibration and conformal prediction worked as expected, but only for grains from the same source as the training data.", "The system did not notice most grains from new varieties. A check based on shape ratios caught Basmati and Karacadag, but not Arborio and Ipsala.", "Moving the camera a little closer did more harm than 10% random noise."])
k.p("If we had stopped at the accuracy table, we would have called the system ready. The other tests show that it is not ready to be used alone in a market. For now it can support a person, with a fixed camera and known varieties.")
k.p("**Future work.** The next steps are clear from the results: collect photos of Bangladeshi varieties with a phone, place a coin or ruler in each photo to correct the scale, combine the ten-feature check and the shape check, set the “Unknown” limit with a few labelled grains of other varieties, and add colour and texture, which may help where shape is not enough.")

k.h("Declarations", 1)
k.p("**Data availability.** Both datasets are public on Kaggle [[d1,d2]]. The complete code is in Appendix A. {{Add the GitHub link here after uploading the project.}}")
k.p("**Funding.** {{Confirm: This work received no funding.}}"); k.p("**Conflict of interest.** {{Confirm: The authors declare no conflict of interest.}}")
k.p("**Ethics.** The study used public images and measurements of rice grains. No people or animals were involved.")
k.p("**Author contributions.** {{Write who did what: data, models, app, writing, checking.}}")
k.p("**AI usage declaration.** The authors used Claude (Anthropic) to help write and check code, organise the results, and draft and edit the text of this report. {{Confirm before submission: All authors have read and checked the work and take full responsibility for it.}}")
k.h("9. References"); k.refs()

# ------------------------------------------------ appendix
s2 = d.add_section(WD_SECTION.NEW_PAGE)
for m in ("left_margin", "right_margin"): setattr(s2, m, Inches(.6))
for m in ("top_margin", "bottom_margin"): setattr(s2, m, Inches(.75))
k.h("Appendix A. Complete Code with Output")
k.p("This appendix holds the project code. The only part left out is the long styling text (CSS and SVG icons) of `app/ui.py`, which changes colours and layout only; each cut is marked in the listing. **Green bars** mark code and **yellow bars** mark the output that the code printed. The notebooks come first, in the order they are run, followed by the shared modules, the app and the tests. Plots made by a notebook are shown small at the end of that notebook; the main figures of this report were redrawn from the same saved results.", size=9.5)
SETUP = None
def nbk(path):
    nb = json.load(open(path, encoding="utf8")); n = path.stem.split("_", 1); first = "".join(nb["cells"][0]["source"]).splitlines()[0].lstrip("# "); k.h(f"A.{int(n[0]) + 1} Notebook {first}", 2)
    imgs, codes = [], []
    def flush():
        if codes: k.code("\n".join(codes)); codes.clear()
    if n[0] == "00": pass
    global SETUP
    for c in nb["cells"]:
        if c["cell_type"] != "code": continue
        src = "".join(c["source"]).rstrip()
        if "ROOT = Path.cwd()" in src:
            if SETUP and n[0] != "00": codes.append("# (same path setup cell as in Notebook 00)"); src = ("import warnings; warnings.filterwarnings(\"ignore\")" if "warnings" in src else "")
            SETUP = True
        if src: codes.append(re.sub(r"\n\s*\n", "\n", src))
        outs = []
        for o in c["outputs"]:
            if "image/png" in o.get("data", {}): imgs.append(o["data"]["image/png"]); continue
            t = "".join(o.get("text", []) or o.get("data", {}).get("text/plain", [])).strip("\n")
            if t and not re.fullmatch(r"\s*\d+\s*", t): outs.append(re.sub(r"\n\s*\n", "\n", t))
        if outs: flush(); k.code("\n".join(outs), out=True, size=6.2)
    flush()
    if n[0] == "00": k.p("Notebook 00 only downloads the data and needs a Kaggle login. It was not run again in the saved copy, so it has no printed output.", size=8.5, color=SEC)
    if imgs:
        q = d.add_paragraph()
        for i, b in enumerate(imgs):
            raw = base64.b64decode(b); from PIL import Image; w, h = Image.open(io.BytesIO(raw)).size; ht = 1.0 if w / h < 2.3 else .8
            q.add_run().add_picture(io.BytesIO(raw), height=Inches(ht)); q.add_run("  "); q._p.xpath(".//wp:docPr")[-1].set("descr", f"Plot {i+1} printed by notebook {n[0]}")
        k.fmt(q, before=2, after=2, line=1.0, align=AL.LEFT); k.p(f"Plots from Notebook {n[0]}", size=8.5, color=SEC, after=6, align=AL.LEFT)
for f in sorted((ROOT / "notebooks").glob("*.ipynb")): nbk(f)
def cut_css(t):
    def f(m):
        n = m.group(0).count("\n"); return m.group(0) if n < 12 else m.group(1) + "\n... [" + str(n) + " lines of CSS / SVG styling text left out here; see app/ui.py] ...\n" + chr(34) * 3
    t = re.sub(r'([rf]*""")(?:.*?)"""', f, t, flags=re.S)
    return "\n".join(l if len(l) < 330 else l[:150] + " ... [long SVG / CSS line cut]" for l in t.splitlines())
def files(num, title, fs):
    k.h(f"A.{num} {title}", 2)
    for f in fs:
        t = f.read_text(encoding="utf8").strip()
        if t: q = k.p(f"**{f.relative_to(ROOT).as_posix()}**", size=9, after=2, align=AL.LEFT); q.paragraph_format.keep_with_next = True; k.code(re.sub(r"\n\s*\n", "\n", cut_css(t) if f.name == "ui.py" else t))
src = [ROOT / "src" / f"{n}.py" for n in "config data models evaluation reliability ood explain robustness image_features pipeline".split()]; files(15, "Shared modules (src)", src)
files(16, "Web app (app)", [ROOT / "app" / "app.py", ROOT / "app" / "utils.py", ROOT / "app" / "views" / "home.py"] + sorted((ROOT / "app" / "views").glob("[0-9]*.py")) + [ROOT / "app" / "ui.py"])
files(17, "Automatic tests (tests)", sorted((ROOT / "tests").glob("*.py"))); k.p("Result of `python -m pytest tests -q` on 28 December 2026:", size=9, after=2); k.code("....................                                                     [100%]\n20 passed in 37.93s", out=True)

# header / footer
sec, s2 = d.sections[0], d.sections[1]; sec.different_first_page_header_footer = True
for s_, w in ((sec, 6.27), (s2, 7.07)):
    s_.header.is_linked_to_previous = s_.footer.is_linked_to_previous = False
    for part, l in ((s_.header, "RiceTrust AI | Project Report"), (s_.footer, "Rice variety identification with explanation and honest confidence")):
        q = part.paragraphs[0]; q.style = st["Normal"]; [q.paragraph_format.tab_stops.add_tab_stop(Inches(x), a) for x, a in ((w, 2),)]
        r = q.add_run(l + "\t"); r.font.size = Pt(8); r.font.color.rgb = SEC; q._p.get_or_add_pPr().append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:{"bottom" if part is s_.header else "top"} w:val="single" w:sz="6" w:space="3" w:color="4F6228"/></w:pBdr>'))
        if part is s_.footer: field(q, "PAGE", 8)
s2.different_first_page_header_footer = False
for pPr in [x for root in [d.element.body] + [y._element for z in (sec, s2) for y in (z.header, z.footer)] for x in root.iter(qn("w:pPr"))]:   # schema order for the elements appended by hand
    order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "numPr", "pBdr", "shd", "tabs", "spacing", "ind", "jc", "outlineLvl", "rPr", "sectPr"]
    ch = sorted(list(pPr), key=lambda e: order.index(e.tag.split("}")[1]) if e.tag.split("}")[1] in order else 9.5)
    for e in ch: pPr.remove(e)
    for e in ch: pPr.append(e)
d.save(HERE / "RiceTrust_Project_Report.docx"); print("saved; refs", len(k.cites), "unused", set(REFS) - set(k.cites), "tables", k.nt, "figures", k.nf)
