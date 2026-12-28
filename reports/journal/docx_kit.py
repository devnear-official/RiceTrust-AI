"""Small helpers on top of python-docx: inline markup, citations, tables, figures, equations, code blocks."""
import re
from pathlib import Path
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from pygments import lex
from pygments.lexers import PythonLexer
from pygments.token import Token

HERE = Path(__file__).parent; FIGS = HERE / "figures"
GREEN, INK, SEC = RGBColor(0x4F, 0x62, 0x28), RGBColor(0x19, 0x19, 0x19), RGBColor(0x55, 0x55, 0x55)

REFS = {
 "cinar19": "Cinar I, Koklu M. Classification of rice varieties using artificial intelligence methods. International Journal of Intelligent Systems and Applications in Engineering. 2019;7(3):188–194. https://doi.org/10.18201/ijisae.2019355381",
 "cinar22": "Cinar I, Koklu M. Identification of rice varieties using machine learning algorithms. Tarim Bilimleri Dergisi (Journal of Agricultural Sciences). 2022;28(2):307–325. https://doi.org/10.15832/ankutbd.862482",
 "koklu21": "Koklu M, Cinar I, Taspinar YS. Classification of rice varieties with deep learning methods. Computers and Electronics in Agriculture. 2021;187:106285. https://doi.org/10.1016/j.compag.2021.106285",
 "cinar21": "Cinar I, Koklu M. Determination of effective and specific physical features of rice varieties by computer vision in exterior quality inspection. Selcuk Journal of Agricultural and Food Sciences. 2021;35(3):229–243. https://doi.org/10.15316/sjafs.2021.252",
 "suma25": "Suma D, Narendra VG, Raviraja Holla M, Darshan Holla M. Morphological features for multi-model rice grain classification. International Journal of Electrical and Computer Engineering. 2025;15(3):3212–3225. https://doi.org/10.11591/ijece.v15i3.pp3212-3225",
 "sokudlor23": "Sokudlor N, Laloon K, Junsiri C, Sudajan S. Enhancing milled rice qualitative classification with machine learning techniques using morphological features of binary images. International Journal of Food Properties. 2023;26(2):2978–2992. https://doi.org/10.1080/10942912.2023.2264533",
 "ruslan22": "Ruslan R, Khairunniza-Bejo S, Jahari M, Ibrahim MF. Weedy rice classification using image processing and a machine learning approach. Agriculture. 2022;12(5):645. https://doi.org/10.3390/agriculture12050645",
 "asif25": "Asif MJ, Khan H, Tehseen R, Ahmad RF, Asad M, Rizvi STH, et al. Exploring convolutional neural networks for rice grain classification: an explainable AI approach. In: International Conference on Frontiers of Information Technology (FIT); 2025. p. 1–6. https://doi.org/10.1109/fit67061.2025.11333634",
 "coronel26": "Coronel-Reyes J, Haro Sarango AF, Delgado-Vera C, Triviño-Sanchez JJ. Comparative evaluation of machine learning algorithms for the identification and morphological classification of rice grains. AgriEngineering. 2026;8(3):100. https://doi.org/10.3390/agriengineering8030100",
 "guo17": "Guo C, Pleiss G, Sun Y, Weinberger KQ. On calibration of modern neural networks. In: Proceedings of the 34th International Conference on Machine Learning (ICML); 2017. https://arxiv.org/abs/1706.04599",
 "platt": "Platt J. Probabilistic outputs for support vector machines and comparisons to regularized likelihood methods. In: Advances in Large Margin Classifiers. MIT Press; 1999. p. 61–74.",
 "zadrozny": "Zadrozny B, Elkan C. Transforming classifier scores into accurate multiclass probability estimates. In: Proceedings of the 8th ACM SIGKDD International Conference on Knowledge Discovery and Data Mining; 2002. p. 694–699. https://doi.org/10.1145/775047.775151",
 "niculescu": "Niculescu-Mizil A, Caruana R. Predicting good probabilities with supervised learning. In: Proceedings of the 22nd International Conference on Machine Learning (ICML); 2005. p. 625–632. https://doi.org/10.1145/1102351.1102430",
 "vovk": "Vovk V, Gammerman A, Shafer G. Algorithmic learning in a random world. 2nd ed. Cham: Springer; 2022. https://doi.org/10.1007/978-3-031-06649-8",
 "angel": "Angelopoulos AN, Bates S. Conformal prediction: a gentle introduction. Foundations and Trends in Machine Learning. 2023;16(4):494–591. https://doi.org/10.1561/2200000101",
 "liu08": "Liu FT, Ting KM, Zhou ZH. Isolation forest. In: 2008 Eighth IEEE International Conference on Data Mining (ICDM); 2008. p. 413–422. https://doi.org/10.1109/ICDM.2008.17",
 "hendrycks": "Hendrycks D, Gimpel K. A baseline for detecting misclassified and out-of-distribution examples in neural networks. In: International Conference on Learning Representations (ICLR); 2017. https://arxiv.org/abs/1610.02136",
 "ovadia": "Ovadia Y, Fertig E, Ren J, Nado Z, Sculley D, Nowozin S, et al. Can you trust your model's uncertainty? Evaluating predictive uncertainty under dataset shift. In: Advances in Neural Information Processing Systems 32 (NeurIPS); 2019. https://arxiv.org/abs/1906.02530",
 "shap17": "Lundberg SM, Lee SI. A unified approach to interpreting model predictions. In: Advances in Neural Information Processing Systems 30 (NeurIPS); 2017. https://arxiv.org/abs/1705.07874",
 "shap20": "Lundberg SM, Erion G, Chen H, DeGrave A, Prutkin JM, Nair B, et al. From local explanations to global understanding with explainable AI for trees. Nature Machine Intelligence. 2020;2(1):56–67. https://doi.org/10.1038/s42256-019-0138-9",
 "xgb": "Chen T, Guestrin C. XGBoost: a scalable tree boosting system. In: Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining; 2016. p. 785–794. https://doi.org/10.1145/2939672.2939785",
 "rf": "Breiman L. Random forests. Machine Learning. 2001;45(1):5–32. https://doi.org/10.1023/A:1010933404324",
 "svm": "Cortes C, Vapnik V. Support-vector networks. Machine Learning. 1995;20(3):273–297. https://doi.org/10.1007/BF00994018",
 "knn": "Cover T, Hart P. Nearest neighbor pattern classification. IEEE Transactions on Information Theory. 1967;13(1):21–27. https://doi.org/10.1109/TIT.1967.1053964",
 "otsu": "Otsu N. A threshold selection method from gray-level histograms. IEEE Transactions on Systems, Man, and Cybernetics. 1979;9(1):62–66. https://doi.org/10.1109/TSMC.1979.4310076",
 "sklearn": "Pedregosa F, Varoquaux G, Gramfort A, Michel V, Thirion B, Grisel O, et al. Scikit-learn: machine learning in Python. Journal of Machine Learning Research. 2011;12:2825–2830. https://jmlr.csail.mit.edu/papers/v12/pedregosa11a.html",
 "d1": "Rice type classification [dataset]. Kaggle, user mssmartypants. https://www.kaggle.com/datasets/mssmartypants/rice-type-classification",
 "d2": "Koklu M. Rice image dataset [dataset]. Kaggle; 2021. https://www.kaggle.com/datasets/muratkokludataset/rice-image-dataset",
}

def shade(el_pr, fill):
    s = OxmlElement("w:shd"); s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), fill); el_pr.append(s)

def field(p, instr, size=None):
    for t, x in (("begin", None), (None, instr), ("separate", None), ("txt", "1"), ("end", None)):
        r = p.add_run()
        if size: r.font.size = Pt(size)
        if t == "txt": r.text = x
        elif t: e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), t); r._r.append(e)
        else: e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = x; r._r.append(e)

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
def mr(t, plain=False): return f'<m:r>{"<m:rPr><m:sty m:val=%sp%s/></m:rPr>" % (chr(34), chr(34)) if plain else ""}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">{t.replace("&", "&amp;").replace("<", "&lt;")}</m:t></m:r>'
def frac(a, b): return f"<m:f><m:num>{a}</m:num><m:den>{b}</m:den></m:f>"
def sub(a, b): return f"<m:sSub><m:e>{a}</m:e><m:sub>{b}</m:sub></m:sSub>"
def sup(a, b): return f"<m:sSup><m:e>{a}</m:e><m:sup>{b}</m:sup></m:sSup>"
def rad(a): return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{a}</m:e></m:rad>'
def par(a, l="(", r=")"): return f'<m:d><m:dPr><m:begChr m:val="{l}"/><m:endChr m:val="{r}"/></m:dPr><m:e>{a}</m:e></m:d>'
def nsum(lo, hi, e): return f'<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>{lo}</m:sub><m:sup>{hi}</m:sup><m:e>{e}</m:e></m:nary>'
p_, y_ = mr("p"), mr("y")
EQ = {
 "shape": mr("Eccentricity = ", True) + rad(mr("1−") + sup(par(frac(mr("b"), mr("a"))), mr("2"))) + mr(",   Roundness = ", True) + frac(mr("4πA"), sup(mr("P"), mr("2"))) + mr(",   AspectRation = ", True) + frac(mr("a"), mr("b")),
 "platt": mr("q = ") + frac(mr("1"), mr("1 + exp", True) + par(mr("−") + par(mr("w·") + mr("logit", True) + par(p_) + mr(" + c")))),
 "brier": mr("Brier = ", True) + frac(mr("1"), mr("n")) + nsum(mr("i=1"), mr("n"), sup(par(sub(mr("q"), mr("i")) + mr(" − ") + sub(y_, mr("i"))), mr("2"))),
 "ece": mr("ECE = ", True) + nsum(mr("k=1"), mr("K"), frac(sub(mr("n"), mr("k")), mr("n")) + par(sub(mr("ȳ"), mr("k")) + mr(" − ") + sub(mr("q̄"), mr("k")), "|", "|")),
 "conf": sub(mr("s"), mr("i")) + mr(" = 1 − ") + mr("P", True) + par(mr("true class of grain i", True)),
 "set": mr("C") + par(mr("x")) + mr(" = ") + par(mr("k : 1 − ") + sub(mr("P"), mr("k")) + par(mr("x")) + mr(" ≤ t"), "{", "}"),
 "flip": mr("Flip rate = ", True) + frac(mr("grains whose predicted class changed", True), mr("all grains", True)),
}

class Kit:
    def __init__(self, doc, font="Georgia", size=10, width=6.27, line=1.15):
        self.d, self.font, self.size, self.w, self.line = doc, font, size, width, line
        self.cites, self.nt, self.nf, self.ne = [], 0, 0, 0
    def _runs(self, p, text, size=None, color=None, bold=None, italic=None):
        for t in re.split(r"(\*\*.+?\*\*|\*[^*]+?\*|`.+?`|\[\[.+?\]\]|\{\{.+?\}\})", text):
            if not t: continue
            b, i, mono, hl = bold, italic, False, False
            if t.startswith("**"): t, b = t[2:-2], True
            elif t.startswith("[["): t = self.cite(t[2:-2])
            elif t.startswith("{{"): t, hl = "[" + t[2:-2] + "]", True
            elif t.startswith("`"): t, mono = t[1:-1], True
            elif t.startswith("*") and len(t) > 2: t, i = t[1:-1], True
            r = p.add_run(t); r.bold, r.italic = b, i; r.font.size = Pt((size or self.size) - (.5 if mono else 0)); self.setfont(r, "Consolas" if mono else self.font)
            if color is not None: r.font.color.rgb = color
            if hl: shade(r._r.get_or_add_rPr(), "FFF2A8")
    @staticmethod
    def setfont(r, f):
        rf = r._r.get_or_add_rPr().get_or_add_rFonts()
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"): rf.set(qn(a), f)
    def cite(self, keys):
        n = []
        for k in keys.split(","):
            assert k in REFS, k
            if k not in self.cites: self.cites.append(k)
            n.append(self.cites.index(k) + 1)
        n.sort(); out, i = [], 0
        while i < len(n):
            j = i
            while j + 1 < len(n) and n[j + 1] == n[j] + 1: j += 1
            out += [f"{n[i]}–{n[j]}"] if j - i >= 2 else [str(x) for x in n[i:j + 1]]; i = j + 1
        return "[" + ",".join(out) + "]"
    def fmt(self, p, before=0, after=6, line=None, align=None, keep=False):
        f = p.paragraph_format; f.space_before, f.space_after, f.line_spacing = Pt(before), Pt(after), line or self.line
        if align is not None: p.alignment = align
        if keep: f.keep_with_next = True
        return p
    def p(self, text, align=AL.JUSTIFY, after=6, **k):
        q = self.d.add_paragraph(style="Normal"); q.paragraph_format.widow_control = True; self._runs(q, text, **k); return self.fmt(q, after=after, align=align)
    def items(self, xs, numbered=False):
        for i, x in enumerate(xs):
            q = self.d.add_paragraph(style="List Number" if numbered else "List Bullet")
            if numbered: self._renum(q, i == 0)
            self._runs(q, x); self.fmt(q, after=3 if i < len(xs) - 1 else 7, align=AL.JUSTIFY)
    def _renum(self, q, first):
        if first:
            num = self.d.part.numbering_part.element; sid = self.d.styles["List Number"].element.pPr.numPr.numId.val
            absid = [n for n in num.findall(qn("w:num")) if n.numId == sid][0].abstractNumId.val
            n = num.add_num(absid); o = n.add_lvlOverride(ilvl=0); o.add_startOverride(1); self._nid = n.numId
        pr = q._p.get_or_add_pPr().get_or_add_numPr(); pr.get_or_add_ilvl().val = 0; pr.get_or_add_numId().val = self._nid
    def h(self, text, level=1, **k):
        q = self.d.add_heading(level=level); r = q.add_run(text); return q
    def cap(self, kind, text, keep):
        n = self.nt = self.nt + 1 if kind == "Table" else self.nt
        if kind == "Figure": self.nf += 1; n = self.nf
        q = self.d.add_paragraph(style="Caption"); self._runs(q, f"**{kind} {n}:** ", size=self.size - 1, color=GREEN); self._runs(q, text, size=self.size - 1, color=INK, italic=False)
        return self.fmt(q, before=6 if kind == "Table" else 2, after=4 if kind == "Table" else 10, line=1.05, align=AL.CENTER, keep=keep)
    def fig(self, name, caption, width=None, alt=None):
        q = self.d.add_paragraph(); q.add_run().add_picture(str(FIGS / f"{name}.png"), width=Inches(width or self.w)); self.fmt(q, before=6, after=2, line=1.0, align=AL.CENTER, keep=True)
        q._p.xpath(".//wp:docPr")[0].set("descr", alt or re.sub(r"[*`]", "", caption)); self.cap("Figure", caption, False)
    def table(self, caption, head, rows, widths, left=1, size=None, boldrows=()):
        size = size or self.size - 1.2; self.cap("Table", caption, True); tw = self.w * 1440; s = sum(widths); ws = [int(tw * x / s) for x in widths]
        t = self.d.add_table(rows=0, cols=len(head)); t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        pr = t._tbl.tblPr; pr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="single" w:sz="10" w:color="4F6228"/><w:bottom w:val="single" w:sz="10" w:color="4F6228"/><w:insideH w:val="single" w:sz="4" w:color="DDE3D0"/></w:tblBorders>'))
        pr.append(parse_xml(f'<w:tblCellMar {nsdecls("w")}><w:top w:w="35" w:type="dxa"/><w:left w:w="70" w:type="dxa"/><w:bottom w:w="35" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar>'))
        od = ["tblStyle", "tblW", "jc", "tblBorders", "tblLayout", "tblCellMar", "tblLook"]; ch = sorted(list(pr), key=lambda e: od.index(e.tag.split("}")[1])); [pr.remove(e) for e in ch]; [pr.append(e) for e in ch]
        for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), ws): g.set(qn("w:w"), str(w))
        for ri, row in enumerate([head] + rows):
            cells = t.add_row().cells; tr = t.rows[-1]._tr.get_or_add_trPr(); tr.append(OxmlElement("w:cantSplit"))
            if ri == 0: tr.append(OxmlElement("w:tblHeader"))
            for ci, (c, v) in enumerate(zip(cells, row)):
                c.width = Emu(ws[ci] * 635); q = c.paragraphs[0]; self._runs(q, str(v), size=size, bold=True if ri == 0 or ri - 1 in boldrows else None, color=RGBColor(255, 255, 255) if ri == 0 else INK)
                self.fmt(q, after=0, line=1.05, align=AL.LEFT if (ci in left if isinstance(left, (list, tuple)) else ci < left) else AL.CENTER, keep=ri < len(rows))
                if ri == 0: shade(c._tc.get_or_add_tcPr(), "4F6228")
                elif ri % 2 == 0: shade(c._tc.get_or_add_tcPr(), "F5F7F0")
                c.vertical_alignment = 1
        self.fmt(self.d.add_paragraph(), after=4, line=.6)
    def eq(self, key):
        self.ne += 1; q = self.d.add_paragraph(); f = q.paragraph_format; f.tab_stops.add_tab_stop(Inches(self.w / 2), 1); f.tab_stops.add_tab_stop(Inches(self.w), 2)
        q.add_run("\t"); q._p.append(parse_xml(f'<m:oMath xmlns:m="{M}" {nsdecls("w")}>{EQ[key]}</m:oMath>')); r = q.add_run(f"\t({self.ne})"); r.font.size = Pt(self.size); self.setfont(r, self.font); self.fmt(q, before=2, after=6)
    def refs(self, size=None):
        for i, k in enumerate(self.cites):
            q = self.d.add_paragraph(); f = q.paragraph_format; self._runs(q, f"[{i+1}]\t" + REFS[k].replace("*", ""), size=size or self.size - .5); self.fmt(q, after=3, line=1.05, align=AL.LEFT)
            f.left_indent, f.first_line_indent = Cm(.9), Cm(-.9); f.tab_stops.add_tab_stop(Cm(.9))
    # ---- code appendix ----
    KW, STR, COM, NUM, FN = "7A3E9D", "2E6B2E", "7A7A7A", "9A4A00", "1B4F9C"
    def _color(self, t):
        return self.COM if t in Token.Comment or t in Token.Literal.String.Doc else self.STR if t in Token.Literal.String else self.NUM if t in Token.Literal.Number else self.KW if t in Token.Keyword or t in Token.Operator.Word else self.FN if t in Token.Name.Function or t in Token.Name.Class else None
    def code(self, src, out=False, size=6.5):
        q = self.d.add_paragraph(); pr = q._p.get_or_add_pPr()
        pr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="{12 if out else 18}" w:space="5" w:color="{"F2A600" if out else "4F6228"}"/></w:pBdr>'))
        shade(pr, "FFFCF3" if out else "F6F7F3"); self.fmt(q, after=4, line=1.0, align=AL.LEFT); q.paragraph_format.widow_control = False
        chunks = [(None, src.rstrip("\n"))] if out else [(self._color(t), v) for t, v in lex(src.strip("\n"), PythonLexer())]
        merged = []
        for c, v in chunks:
            if merged and (merged[-1][0] == c or not v.strip()): merged[-1][1] += v
            else: merged.append([c, v])
        if merged: merged[-1][1] = merged[-1][1].rstrip("\n")
        for c, v in merged:
            r = OxmlElement("w:r"); r.append(parse_xml(f'<w:rPr {nsdecls("w")}><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas" w:eastAsia="Consolas"/><w:noProof/><w:color w:val="{c or "262626"}"/><w:sz w:val="{round(size*2)}"/><w:szCs w:val="{round(size*2)}"/></w:rPr>'))
            for i, ln in enumerate(v.split("\n")):
                if i: r.append(OxmlElement("w:br"))
                if ln: t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = re.sub(r"[\x00-\x08\x0b-\x1f]", "", ln.replace("\t", "    ")); r.append(t)
            q._p.append(r)
