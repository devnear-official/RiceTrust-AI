"""Print-quality (300 dpi) figures for the project report and the journal manuscript.
Uses only saved data, saved models and saved result files. Nothing is trained or tuned here.
Run from the project root:  python reports/journal/make_figures.py"""
import sys, json, warnings
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]; sys.path.insert(0, str(ROOT)); warnings.filterwarnings("ignore")
import cv2, joblib, numpy as np, pandas as pd, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from matplotlib.colors import LinearSegmentedColormap
from sklearn.metrics import confusion_matrix
from src import config as C, image_features as IF, reliability as R, explain as X
from src.pipeline import TrustPipeline

OUT = Path(__file__).parent / "figures"; OUT.mkdir(exist_ok=True)
RES, F = C.RESULTS_DIR, C.FEATURE_COLS
INK, SEC, GRID, AX = "#191919", "#555555", "#e7e7e7", "#c2c2c2"
GON, JAS, AQ, YEL, GREY = "#257de0", "#f47230", "#00b894", "#f2a600", "#8a8a8a"
SEQ = LinearSegmentedColormap.from_list("b", ["#ffffff", "#9dc8f7", "#257de0", "#0e3d7e"])
DIV = LinearSegmentedColormap.from_list("d", ["#1b64be", "#efefef", "#c8501a"])
plt.rcParams.update({"font.family": "Times New Roman", "mathtext.fontset": "stix", "font.size": 8.5, "axes.titlesize": 9, "axes.titleweight": "bold", "axes.titlelocation": "left",
    "axes.edgecolor": AX, "axes.labelcolor": SEC, "xtick.color": SEC, "ytick.color": SEC, "text.color": INK, "axes.grid": True, "grid.color": GRID,
    "grid.linewidth": .6, "axes.axisbelow": True, "axes.spines.top": False, "axes.spines.right": False, "legend.frameon": False,
    "legend.fontsize": 8, "savefig.dpi": 300, "savefig.facecolor": "white", "lines.linewidth": 1.8})
def save(n): plt.savefig(OUT / f"{n}.png", bbox_inches="tight", pad_inches=.05); plt.close()

df = pd.read_csv(C.DATA_PROCESSED / "clean_all.csv"); vb = pd.read_csv(C.DATA_PROCESSED / "val_b.csv")
te = pd.read_csv(C.DATA_PROCESSED / "test.csv"); d2 = pd.read_csv(C.DATA_EXTERNAL / "d2_features.csv")
tp = TrustPipeline(); g, j = df[df.Class == 0], df[df.Class == 1]

# 1 pipeline
fig, ax = plt.subplots(figsize=(6.5, 3.0)); ax.set_xlim(-.6, 129); ax.set_ylim(0, 59); ax.axis("off")
def box(x, y, w, h, t, s, fc, ec):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=1.6", fc=fc, ec=ec, lw=1.1))
    ax.text(x + w / 2, y + h * .66, t, ha="center", va="center", weight="bold", size=6.9); ax.text(x + w / 2, y + h * .30, s, ha="center", va="center", size=6.3, color=SEC)
def arr(a, b, **k): ax.annotate("", b, a, arrowprops=dict(arrowstyle="-|>", color="#666666", lw=1.1, shrinkA=0, shrinkB=0, **k))
top = [("Grain input", "photo or 10\nmeasurements"), ("Input check", "columns, numbers,\narea > 0"), ("XGBoost", "raw probability\nof Jasmine"), ("Calibration", "Platt scaling\n(Val-A)"), ("Conformal set", "alpha = 0.01\n(Val-B)")]
for i, (t, s) in enumerate(top):
    box(i * 26.5, 42, 22, 16, t, s, "#eef5fd" if i else "#f4f4f4", GON if i else GREY)
    if i: arr((i * 26.5 - 4.5, 50), (i * 26.5, 50))
box(26.5, 21, 22, 15, "Isolation Forest", "unfamiliar grain?\n(99th pct, Val-B)", "#e9f9f5", AQ); arr((37.5, 42), (37.5, 36))
box(79.5, 21, 48.5, 15, "Decision rule", "checked in order: unfamiliar grain or empty\nset, then two classes, then one class", "#fff4ec", JAS)
arr((48.5, 28.5), (79.5, 28.5)); arr((117, 42), (117, 36))
for x, t, s, c in [(53, "Unknown", "do not name", GREY), (79.5, "Needs Inspection", "ask a person", YEL), (106, "Jasmine / Gonen", "give the name", JAS)]:
    box(x, 1, 22, 12, t, s, "white", c)
ax.plot([64, 117], [17, 17], color="#666666", lw=1.1); ax.plot([103.7, 103.7], [21, 17], color="#666666", lw=1.1)
for x in (64, 90.5, 117): arr((x, 17), (x, 13))
box(0, 1, 46, 12, "SHAP explanation", "which measurements drove the answer", "#f4f0fd", "#6a4ce2")
ax.plot([64, 64], [42, 38.5], color="#6a4ce2", lw=1, ls="--"); ax.plot([64, 53], [38.5, 38.5], color="#6a4ce2", lw=1, ls="--"); ax.plot([53, 53], [38.5, 17], color="#6a4ce2", lw=1, ls="--"); ax.plot([53, 23], [17, 17], color="#6a4ce2", lw=1, ls="--")
ax.annotate("", (23, 13), (23, 17.2), arrowprops=dict(arrowstyle="-|>", color="#6a4ce2", lw=1, shrinkA=0, shrinkB=0))
save("fig_pipeline")

# 2 D2 samples
V = ["Arborio", "Basmati", "Ipsala", "Jasmine", "Karacadag"]; fig, ax = plt.subplots(2, 5, figsize=(6.5, 2.7))
for i, v in enumerate(V):
    im = cv2.imread(str(sorted((C.DATA_EXTERNAL / "images" / v).glob("*.jpg"))[0])); m = IF._grain_mask(cv2.cvtColor(im, cv2.COLOR_BGR2GRAY)); o = im.copy()
    cv2.drawContours(o, cv2.findContours(m, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)[0], -1, (0, 220, 60), 2)
    for a, q in ((ax[0, i], im), (ax[1, i], o)): a.imshow(q[..., ::-1]); a.axis("off")
    ax[0, i].set_title(v, loc="center")
plt.subplots_adjust(wspace=.05, hspace=.05); save("fig_samples")

# 3 class balance + effect size
fig, ax = plt.subplots(1, 2, figsize=(6.5, 2.5), gridspec_kw={"width_ratios": [1, 1.7]})
b = ax[0].bar(["Gonen", "Jasmine"], [len(g), len(j)], color=[GON, JAS], width=.55); ax[0].grid(axis="x", visible=False); ax[0].set_ylim(0, 11800)
for r, n in zip(b, (len(g), len(j))): ax[0].text(r.get_x() + r.get_width() / 2, n + 150, f"{n:,}\n({n/len(df):.1%})", ha="center", va="bottom", size=8)
ax[0].set_title("(a) Grains per class"); ax[0].set_ylabel("Number of grains")
dd = pd.Series({f: abs(j[f].mean() - g[f].mean()) / np.sqrt((j[f].var() + g[f].var()) / 2) for f in F}).sort_values()
ax[1].barh(dd.index, dd.values, color=GON, height=.6); ax[1].grid(axis="y", visible=False); ax[1].set_xlim(0, 5.3)
for i, v in enumerate(dd): ax[1].text(v + .06, i, f"{v:.2f}", va="center", size=7.5)
ax[1].set_title("(b) Class separation (absolute Cohen's d)"); plt.tight_layout(); save("fig_classes")

# 4 histograms
fig, axes = plt.subplots(2, 5, figsize=(6.8, 3.1))
for a, f in zip(axes.ravel(), F):
    bins = np.linspace(df[f].quantile(.001), df[f].quantile(.999), 40)
    for d, c, n in ((g, GON, "Gonen"), (j, JAS, "Jasmine")): a.hist(d[f], bins=bins, density=True, histtype="stepfilled", color=c, alpha=.35); a.hist(d[f], bins=bins, density=True, histtype="step", color=c, lw=1.2, label=n)
    a.set_title(f, size=8); a.set_yticks([]); a.tick_params(labelsize=6.5); a.grid(False); a.locator_params(axis="x", nbins=3)
h, l = axes[0, 0].get_legend_handles_labels(); fig.legend(h, l, ncol=2, loc="upper center", bbox_to_anchor=(.5, 1.05)); plt.tight_layout(); save("fig_hist")

# 5 correlation
c = df[F].corr(); fig, ax = plt.subplots(figsize=(5.2, 4.1)); im = ax.imshow(c, cmap=DIV, vmin=-1, vmax=1); ax.grid(False)
ax.set_xticks(range(10), F, rotation=40, ha="right"); ax.set_yticks(range(10), F)
for a in range(10):
    for q in range(10): ax.text(q, a, f"{c.iloc[a, q]:.2f}", ha="center", va="center", size=6.8, color="white" if abs(c.iloc[a, q]) > .7 else INK)
for s in ax.spines.values(): s.set_visible(False)
cb = plt.colorbar(im, shrink=.8); cb.outline.set_visible(False); cb.set_label("Pearson correlation"); save("fig_corr")

# 6 scatter
fig, ax = plt.subplots(figsize=(4.6, 2.9)); s = df.sample(4000, random_state=42)
for k, c_, n in ((0, GON, "Gonen"), (1, JAS, "Jasmine")): q = s[s.Class == k]; ax.scatter(q.MinorAxisLength, q.Roundness, s=7, color=c_, alpha=.45, lw=0, label=n)
ax.set_xlabel("MinorAxisLength (pixels)"); ax.set_ylabel("Roundness"); lg = ax.legend(loc="lower right", markerscale=2.2); [h.set_alpha(1) for h in lg.legend_handles]; save("fig_scatter")

# 7 models
m = pd.read_csv(RES / "model_comparison.csv").sort_values("accuracy_mean"); fig, ax = plt.subplots(1, 2, figsize=(6.5, 2.2), sharey=True)
for a, k, t in ((ax[0], "accuracy", "(a) Accuracy"), (ax[1], "roc_auc", "(b) ROC-AUC")):
    a.errorbar(m[k + "_mean"], m.model, xerr=m[k + "_std"], fmt="o", color=GON, ms=6, capsize=3, lw=1.3); a.set_title(t)
    a.set_xlim(*( (.985, .994) if k == "accuracy" else (.996, 1.0)))
    for x_, y_ in zip(m[k + "_mean"], range(len(m))): a.annotate(f"{x_:.4f}", (x_, y_), (0, 5), textcoords="offset points", ha="center", size=7)
ax[0].set_ylim(-.5, 5.7); plt.tight_layout(); save("fig_models")

# 8 test confusion + outcome (frozen model; no re-fit)
y = te.Class.values; pr = tp.model.predict(te[F]); out = tp.predict(te[F]); fig, ax = plt.subplots(1, 2, figsize=(6.5, 2.4), gridspec_kw={"width_ratios": [1, 1.5]})
def cmplot(a, cm, lab, size=9):
    a.imshow(cm, cmap=SEQ); a.grid(False); a.set_xticks(range(len(lab)), lab, rotation=0 if len(lab) < 3 else 30, ha="center" if len(lab) < 3 else "right"); a.set_yticks(range(len(lab)), lab); a.set_xlabel("Predicted"); a.set_ylabel("True")
    for (r, k), v in np.ndenumerate(cm): a.text(k, r, f"{v:,}", ha="center", va="center", size=size, color="white" if v > cm.max() * .45 else INK)
    for s_ in a.spines.values(): s_.set_visible(False)
cmplot(ax[0], confusion_matrix(y, pr), ["Gonen", "Jasmine"]); ax[0].set_title("(a) Every grain answered")
ans = out.decision.isin(["Jasmine", "Gonen"]).values; wrong = (out.p_jasmine.values >= .5).astype(int) != y
rate = [wrong[ans].mean() * 100, wrong[~ans].mean() * 100]; b = ax[1].barh([f"Answered\n({ans.sum():,} grains)", f"Held back\n({(~ans).sum()} grains)"], rate, color=[GON, YEL], height=.5); ax[1].invert_yaxis(); ax[1].grid(axis="y", visible=False)
for i, (r, n) in enumerate(zip(rate, (wrong[ans].sum(), wrong[~ans].sum()))): ax[1].text(r + .3, i, f"{r:.2f}%  ({n} errors)", va="center", size=8)
ax[1].set_xlim(0, 28); ax[1].set_xlabel("Error rate if the model were forced to answer (%)"); ax[1].set_title("(b) Where the 37 errors are"); plt.tight_layout(); save("fig_test")

# 9 reliability + selective
fig, ax = plt.subplots(1, 2, figsize=(6.5, 2.8)); praw = tp.model.predict_proba(vb[F])[:, 1]; ax[0].plot([0, 1], [0, 1], color=GREY, ls="--", lw=1.1, label="Perfect")
for p, c_, n, mk in ((praw, GON, "Raw XGBoost", "o"), (tp.cal.predict(praw), JAS, "After Platt", "s")): x_, y_, _ = R.reliability_points(vb.Class, p); ax[0].plot(x_, y_, marker=mk, color=c_, ms=5, label=n)
ax[0].set_xlabel("Mean predicted P(Jasmine)"); ax[0].set_ylabel("Observed share of Jasmine"); ax[0].legend(loc="lower right"); ax[0].set_title("(a) Reliability diagram")
s = pd.read_csv(RES / "selective_valB.csv"); s = s[s.coverage > .85]; ax[1].plot(s.coverage * 100, s.error * 100, color=GON); ax[1].invert_xaxis(); ax[1].set_ylim(0, 1.7)
ax[1].set_xlabel("Grains answered (%)"); ax[1].set_ylabel("Error on answered grains (%)"); ax[1].set_title("(b) Fewer answers, fewer errors"); plt.tight_layout(); save("fig_reliability")

# 10 SHAP beeswarm + local
exp, tf = X.make_explainer(tp.model, pd.read_csv(C.DATA_PROCESSED / "train.csv")[F], 300); Xb = vb[F]
sv = X.shap_values(exp, tf, Xb.sample(800, random_state=C.SEED)); order = np.argsort(np.abs(sv.values).mean(0))[::-1][:8][::-1]; rng = np.random.default_rng(0)
fig, ax = plt.subplots(figsize=(5.8, 2.9))
for i, k in enumerate(order):
    v = sv.values[:, k]; r = pd.Series(sv.data[:, k]).rank(pct=True); h_, e_ = np.histogram(v, 60); dens = h_[np.clip(np.digitize(v, e_) - 1, 0, 59)] / h_.max()
    q = ax.scatter(v, i + rng.uniform(-1, 1, len(v)) * dens * .36, c=r, cmap=DIV, s=5, lw=0)
ax.set_yticks(range(8), [F[k] for k in order]); ax.axvline(0, color=AX, lw=1); ax.set_xlabel("SHAP value (left: towards Gonen, right: towards Jasmine)")
cb = plt.colorbar(q, ticks=[.02, .98], shrink=.8); cb.ax.set_yticklabels(["low", "high"]); cb.set_label("Feature value"); cb.outline.set_visible(False); save("fig_shap")
p = tp.cal.predict(tp.model.predict_proba(Xb)[:, 1]); yv = vb.Class.values; bad = np.where((p >= .5) != yv)[0][0]; bor = np.argmin(np.abs(p - .5)); fig, ax = plt.subplots(1, 2, figsize=(6.8, 2.6))
for a, i, t in ((ax[0], bad, "(a) Wrong answer"), (ax[1], bor, "(b) Borderline grain")):
    e = X.shap_values(exp, tf, Xb.iloc[[i]]); z = pd.Series(e.values[0], index=[f"{n} = {x_:.3g}" if x_ < 1000 else f"{n} = {x_:.0f}" for n, x_ in zip(F, Xb.iloc[i])]); z = z[z.abs() > 1e-6]; z = z.reindex(z.abs().sort_values().index)
    a.barh(z.index, z.values, color=[JAS if v > 0 else GON for v in z], height=.6); a.axvline(0, color=AX, lw=1); a.tick_params(axis="y", labelsize=7); a.margins(x=.2); a.grid(axis="y", visible=False)
    for k, v in enumerate(z): a.text(v, k, f" {v:+.2f} ", va="center", ha="left" if v > 0 else "right", size=6.8)
    a.set_title(f"{t}: true {'Jasmine' if yv[i] else 'Gonen'}, P(Jasmine) = {p[i]:.3f}", size=7.8, loc="right"); a.set_xlabel("SHAP value")
plt.tight_layout(); save("fig_shap_local")

# 11 robustness
r = pd.read_csv(RES / "robustness_valB.csv"); fig, ax = plt.subplots(1, 2, figsize=(6.5, 2.5), sharey=True); lr = joblib.load(C.MODELS_DIR / "lr_model.joblib")
from src import robustness as RB
q = r[r.test == "gaussian"]; ax[0].plot(q.level, q.accuracy * 100, "o-", color=GON, ms=5); ax[0].set_xlabel("Random measurement noise (%)"); ax[0].set_ylabel("Accuracy (%)"); ax[0].set_title("(a) Random noise, XGBoost")
q = r[r.test == "camera_scale"]; sc = q.level.values; la = [lr.score(RB.camera_scale(Xb, s_), yv) * 100 for s_ in sc]
ax[1].plot(sc, q.accuracy * 100, "o-", color=GON, ms=5, label="XGBoost"); ax[1].plot(sc, la, "s-", color=JAS, ms=5, label="Logistic Regression"); ax[1].legend(loc="lower left"); ax[1].set_xlabel("Camera scale factor"); ax[1].set_title("(b) Change of camera distance"); ax[1].set_xticks(sc)
for a in ax: a.set_ylim(83, 100.5)
print("LR scale:", dict(zip(sc, np.round(la, 2)))); plt.tight_layout(); save("fig_robust")

# 12 unseen varieties
f_, s_ = pd.read_csv(RES / "cross_dataset_full_model.csv").set_index("Variety"), pd.read_csv(RES / "cross_dataset_scale_free.csv").set_index("Variety"); vs = ["Basmati", "Arborio", "Ipsala", "Karacadag", "Jasmine"]
fig, ax = plt.subplots(1, 2, figsize=(6.8, 2.6)); left = np.zeros(5)
for k, c_ in (("Gonen", GON), ("Jasmine", JAS), ("Needs Inspection", YEL), ("Unknown", GREY)):
    v = f_.loc[vs, k].values * 100; ax[0].barh(vs, v, left=left, color=c_, label=k, height=.62, edgecolor="white", lw=1)
    for i, x_ in enumerate(v):
        if x_ > 12: ax[0].text(left[i] + x_ / 2, i, f"{x_:.1f}%", ha="center", va="center", color="white", size=7.5, weight="bold")
    left += v
ax[0].invert_yaxis(); ax[0].grid(False); ax[0].set_xlabel("Share of grains (%)"); ax[0].set_title("(a) Answer of the main system"); ax[0].legend(ncol=2, loc="upper center", bbox_to_anchor=(.45, -.22), columnspacing=1, handlelength=1.2)
yy = np.arange(5); w = .36
for o_, t, c_, n in ((-w / 2, f_, GON, "10 features"), (w / 2, s_, AQ, "Shape only")):
    v = t.loc[vs, "OOD_flag_rate"].values * 100; ax[1].barh(yy + o_, v, w - .03, color=c_, label=n)
    for i, x_ in enumerate(v): ax[1].text(x_ + 1, i + o_, f"{x_:.1f}", va="center", size=7)
ax[1].set_yticks(yy, vs); ax[1].invert_yaxis(); ax[1].set_xlim(0, 109); ax[1].grid(axis="y", visible=False); ax[1].set_xlabel("Grains flagged as unfamiliar (%)"); ax[1].set_title("(b) Flag rate"); ax[1].legend(ncol=2, loc="upper center", bbox_to_anchor=(.45, -.22)); plt.tight_layout(); save("fig_unseen")

# 13 feature subsets
s = pd.read_csv(RES / "feature_subsets.csv"); fig, ax = plt.subplots(figsize=(4.8, 2.5))
for k, c_, n, mk in (("XGBoost", GON, "XGBoost", "o"), ("LR", JAS, "Logistic Regression", "s")): ax.errorbar(s.n_features + (.06 if k == "LR" else -.06), s[k + "_acc"] * 100, s[k + "_std"] * 100, marker=mk, color=c_, ms=4.5, lw=1.5, elinewidth=.8, capsize=2, label=n)
ax.set_xticks(range(1, 11)); ax.set_xlabel("Number of features (added in SHAP order)"); ax.set_ylabel("5-fold CV accuracy (%)"); ax.legend(loc="lower right"); save("fig_subsets")

# 14 five-variety detector (same split as notebook 13, saved model)
from sklearn.model_selection import train_test_split
idx = np.arange(len(d2)); _, t_ = train_test_split(idx, test_size=.4, stratify=d2.Variety, random_state=C.SEED); _, ti = train_test_split(t_, test_size=.5, stratify=d2.Variety.iloc[t_], random_state=C.SEED)
t5 = d2.iloc[ti]; m5 = joblib.load(C.MODELS_DIR / "variety5.joblib")["full"]; p5 = m5["model"].predict(t5[F]); print("5-variety test acc", (p5 == t5.Variety.values).mean())
l = pd.read_csv(RES / "variety5_leave_one_out.csv").sort_values("flagged_as_not_sure_or_unknown", ascending=False); fig, ax = plt.subplots(1, 2, figsize=(6.6, 2.9), gridspec_kw={"width_ratios": [1.1, 1]})
cmplot(ax[0], confusion_matrix(t5.Variety, p5, labels=V), V, 8); ax[0].set_title("(a) Test confusion matrix"); v = l.flagged_as_not_sure_or_unknown * 100; ax[1].barh(l.left_out_variety, v, color=GON, height=.58); ax[1].invert_yaxis(); ax[1].set_xlim(0, 115); ax[1].grid(axis="y", visible=False)
for i, x_ in enumerate(v): ax[1].text(x_ + 1.5, i, f"{x_:.1f}%", va="center", size=8)
ax[1].set_xlabel("Refused to name the variety (%)"); ax[1].set_title("(b) Variety left out of training"); plt.tight_layout(); save("fig_five")
import base64, io
from PIL import Image
nb = json.load(open(ROOT / "notebooks" / "13_rice_detector_demo.ipynb", encoding="utf8")); ims = [o["data"]["image/png"] for c_ in nb["cells"] for o in c_.get("outputs", []) if "image/png" in o.get("data", {})]
a_, b_ = [Image.open(io.BytesIO(base64.b64decode(ims[k]))).convert("RGB") for k in (2, 6)]
def photo(im):   # keep only the photo half (black canvas) of the notebook output
    g_ = np.array(im.convert("L"))[:, : int(im.width * .47)] < 40; r_ = np.where(g_.mean(1) > .5)[0]; c2 = np.where(g_[r_[0]:r_[-1]].mean(0) > .5)[0]; return im.crop((c2[0], r_[0], c2[-1], r_[-1])).resize((int((c2[-1] - c2[0]) * 600 / (r_[-1] - r_[0])), 600), Image.LANCZOS)
a_, b_ = photo(a_), photo(b_); fig, ax = plt.subplots(1, 2, figsize=(6, 2.5), gridspec_kw={"width_ratios": [a_.width, b_.width]})
for q_, im, t in ((ax[0], a_, "(a) Six Basmati test grains: all named Basmati"), (ax[1], b_, "(b) Touching pair skipped")): q_.imshow(im); q_.axis("off"); q_.set_title(t, size=8)
plt.tight_layout(); save("fig_photo")
sh = [Image.open(ROOT / "reports" / "screenshots" / n).convert("RGB") for n in ("01_home.jpg", "02_predict_jasmine.jpg", "03_predict_basmati_warning.jpg", "05_robustness_lab.jpg")]
w_, h_ = sh[0].size; cv = Image.new("RGB", (2 * w_ + 30, 2 * h_ + 30), "white")
for k, i in enumerate(sh): cv.paste(i.resize((w_, h_)), ((k % 2) * (w_ + 30), (k // 2) * (h_ + 30)))
cv.save(OUT / "fig_app.png")
mid = (tp.cal.predict(praw) > .1) & (tp.cal.predict(praw) < .9); print("Val-B grains with 0.1<p<0.9:", mid.sum(), "of", len(mid), "wrong all/mid", ((tp.cal.predict(praw) >= .5) != vb.Class.values).sum(), (((tp.cal.predict(praw) >= .5) != vb.Class.values) & mid).sum())
print("done", len(list(OUT.glob("*.png"))))
