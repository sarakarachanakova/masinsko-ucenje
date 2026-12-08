"""Ја гради проектната документација врз шаблонот на ФИКТ (template.docx)."""
import json
import re
import sys
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

PROJ = Path(sys.argv[1])
TEMPLATE = Path(sys.argv[2])
OUT = Path(sys.argv[3])
PAGES = json.loads(Path(sys.argv[4]).read_text()) if len(sys.argv) > 4 else {}
toc_entries = []
FIG = PROJ / "results" / "figures"
TAB = PROJ / "results" / "tables"
M = json.loads((PROJ / "results" / "metrics.json").read_text(encoding="utf-8"))
METALS = ["Cu", "Zn", "Ni", "Pb", "Cr", "Cd", "As", "Hg"]
FONT = "Times New Roman"
TEXT_W = 16.0  # cm, A4 со маргини 2.5 cm

doc = Document(TEMPLATE)
body = doc.element.body


# ============================================================================ помошни функции
def set_font(run, size=12, name=FONT, bold=None, italic=None):
    run.font.name = name
    run.font.size = Pt(size)
    rpr = run._r.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(a), name)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def style_font(style, size, bold=False, name=FONT):
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = False
    style.font.color.rgb = None
    rpr = style.element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(a), name)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if fonts.get(qn(a)) is not None:
            del fonts.attrib[qn(a)]


TOKENS = re.compile(r"(\*\*.+?\*\*|//.+?//|\^\^.+?\^\^|,,.+?,,)")


def add_rich(p, text, size=12, base_bold=False, base_italic=False):
    for part in TOKENS.split(text):
        if not part:
            continue
        bold, italic, sup, sub = base_bold, base_italic, False, False
        if part.startswith("**"):
            part, bold = part[2:-2], True
        elif part.startswith("//"):
            part, italic = part[2:-2], True
        elif part.startswith("^^"):
            part, sup = part[2:-2], True
        elif part.startswith(",,"):
            part, sub = part[2:-2], True
        r = p.add_run(part)
        set_font(r, size, bold=bold, italic=italic)
        if sup:
            r.font.superscript = True
        if sub:
            r.font.subscript = True
    return p


def P(text, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12, space_after=6):
    p = doc.add_paragraph(style="TextMK")
    p.alignment = align
    if not indent:
        p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_after = Pt(space_after)
    return add_rich(p, text, size)


def bullet(text, symbol="–"):
    p = doc.add_paragraph(style="TextMK")
    pf = p.paragraph_format
    pf.left_indent = Cm(1.25)
    pf.first_line_indent = Cm(-0.6)
    pf.space_after = Pt(3)
    pf.tab_stops.add_tab_stop(Cm(1.25))
    add_rich(p, f"{symbol}\t{text}")
    return p


def numbered(items):
    for i, t in enumerate(items, 1):
        bullet(t, symbol=f"{i}.")


def EQ(expr, num):
    p = doc.add_paragraph(style="TextMK")
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(6)
    pf.tab_stops.add_tab_stop(Cm(TEXT_W / 2), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(TEXT_W), WD_TAB_ALIGNMENT.RIGHT)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_rich(p, "\t")
    add_rich(p, expr, base_italic=True)
    add_rich(p, f"\t({num})")


def H1(text, center=False, page_break=True, toc=True):
    p = doc.add_paragraph(style="Heading 1" if toc else "TextMK")
    p.paragraph_format.page_break_before = page_break
    p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    set_font(r, 14, bold=True)
    if toc:
        toc_entries.append((1, text))
    return p


def H2(text):
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    set_font(r, 12, bold=True)
    toc_entries.append((2, text))
    return p


_bookmark_id = [100]


def bookmark(p, name):
    _bookmark_id[0] += 1
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(_bookmark_id[0]))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(_bookmark_id[0]))
    ppr = p._p.find(qn("w:pPr"))
    (ppr.addnext if ppr is not None else lambda e: p._p.insert(0, e))(start)
    p._p.append(end)


def field(p, instr, placeholder="", size=12):
    def fld(kind):
        r = p.add_run()
        e = OxmlElement("w:fldChar")
        e.set(qn("w:fldCharType"), kind)
        r._r.append(e)
        set_font(r, size)
    fld("begin")
    r = p.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    r._r.append(it)
    fld("separate")
    r = p.add_run(placeholder)
    set_font(r, size)
    fld("end")


chapter = [0]
fig_count, tab_count, eq_count = {}, {}, {}
figures, tables = [], []


def eqn(expr):
    c = chapter[0]
    eq_count[c] = eq_count.get(c, 0) + 1
    num = f"{c}.{eq_count[c]}"
    EQ(expr, num)
    return num


def FIGURE(path, caption, width=15.5):
    c = chapter[0]
    fig_count[c] = fig_count.get(c, 0) + 1
    num = f"{c}.{fig_count[c]}"
    p = doc.add_paragraph(style="TextMK")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(path), width=Cm(width))
    cap = doc.add_paragraph(style="TextMK")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_after = Pt(12)
    add_rich(cap, f"**Сл. {num}:** {caption}", size=11)
    bm = f"_Fig_{num.replace('.', '_')}"
    bookmark(cap, bm)
    figures.append((f"Сл. {num}", caption, bm))
    return num


def borders(table):
    tblpr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "000000")
        b.append(e)
    tblpr.append(b)


def shade(cell, fill="D9D9D9"):
    tcpr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:color"), "auto")
    s.set(qn("w:fill"), fill)
    tcpr.append(s)


def make_table(header, rows, widths, size=10, align=None, bold_first_col=False):
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    borders(t)
    tblpr = t._tbl.tblPr
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:w"), str(sum(Cm(w).twips for w in widths)))
    tblw.set(qn("w:type"), "dxa")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(Cm(w).twips))
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.width = Cm(widths[j])
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.line_spacing = 1.0
            if align:
                p.alignment = align[j]
            if i < len(rows) and len(rows) <= 25:
                p.paragraph_format.keep_with_next = True
            if i == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                shade(cell)
            add_rich(p, str(val), size=size, base_bold=(i == 0) or (bold_first_col and j == 0))
    return t


def TABLE(caption, header, rows, widths, size=10, align=None, bold_first_col=False):
    c = chapter[0]
    tab_count[c] = tab_count.get(c, 0) + 1
    num = f"{c}.{tab_count[c]}"
    cap = doc.add_paragraph(style="TextMK")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.keep_with_next = True
    cap.paragraph_format.space_before = Pt(6)
    add_rich(cap, f"**Табела {num}:** {caption}", size=11)
    bm = f"_Tab_{num.replace('.', '_')}"
    bookmark(cap, bm)
    tables.append((f"Табела {num}", caption, bm))
    make_table(header, rows, widths, size, align, bold_first_col)
    spacer = doc.add_paragraph(style="TextMK")
    spacer.paragraph_format.space_after = Pt(4)
    return num


def code_block(text):
    for line in text.rstrip().splitlines():
        p = doc.add_paragraph(style="TextMK")
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.line_spacing = 1.0
        pf.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(line if line else " ")
        set_font(r, 8.5, name="Courier New")


def fmt(x, d=3):
    return f"{x:.{d}f}"


def pm(pair, d=3):
    return f"{pair[0]:.{d}f} ± {pair[1]:.{d}f}"


# ============================================================================ стилови
st = doc.styles
body_style = st.add_style("TextMK", WD_STYLE_TYPE.PARAGRAPH)
body_style.base_style = st["Normal"]
style_font(body_style, 12)
pf = body_style.paragraph_format
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
pf.first_line_indent = Cm(1.0)
pf.line_spacing = 1.5
pf.space_before = Pt(0)
pf.space_after = Pt(6)

for name, size in (("Heading 1", 14), ("Heading 2", 12)):
    s = st[name]
    style_font(s, size, bold=True)
    s.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    s.paragraph_format.space_before = Pt(12 if name == "Heading 2" else 0)
    s.paragraph_format.space_after = Pt(12 if name == "Heading 1" else 6)
    s.paragraph_format.keep_with_next = True
    s.paragraph_format.line_spacing = 1.15
    s.paragraph_format.first_line_indent = Cm(0)

# ============================================================================ насловна страна
TITLE = ("Детекција на загадување на почвата со длабоко принудно учење "
         "и објаснувачка вештачка интелигенција")
paras = doc.paragraphs


def replace_text(p, text):
    runs = [r for r in p.runs]
    target = next((r for r in runs if r.text.strip()), runs[0])
    target.text = text
    for r in runs:
        if r is not target:
            r.text = ""


# долгиот наслов зафаќа три реда, па се бришат три празни реда за датумот да остане на насловната страна
for i in (24, 23, 22):
    assert not paras[i].text.strip()
    paras[i]._p.getparent().remove(paras[i]._p)
replace_text(paras[13], TITLE)
replace_text(paras[14], "Проект по ")
replace_text(paras[15], "Машинско учење и препознавање на облици")
date_p = next(p for p in paras if "Битола, месец" in p.text)
replace_text(date_p, "Битола, октомври 2026 година")
author = doc.tables[0].cell(1, 1).paragraphs[0]
replace_text(author, "Сара Карачанакова, бр. индекс ______")

# сè по насловната страна (апстракт, упатства, примери) се брише
children = list(body.iterchildren())
date_idx = children.index(date_p._p)
for el in children[date_idx + 1:]:
    if el.tag != qn("w:sectPr"):
        body.remove(el)

# ============================================================================ податоци за текстот
R, S = M["risk"], M["source"]
cvR, cvS = R["cv"], S["cv"]
DQN = "DQN агент (наш)"
er = M["er_share_overall"]
pca_ev = M["pca_explained_variance"]
risk_dist = M["risk_distribution"]
sites = M["samples_per_site"]
desc = pd.read_csv(TAB / "dataset_with_indices.csv")
medians = desc.groupby("site")[METALS + ["RI"]].median()
exceed = pd.read_csv(TAB / "exceedance_pct_by_site.csv", index_col=0)
loadings = pd.read_csv(TAB / "pca_loadings.csv", index_col=0)
rho = pd.read_csv(TAB / "spearman_correlation.csv", index_col=0)
risk_by_site = pd.crosstab(desc["site"], desc["risk"])
SITE_ORDER = ["Парк", "Депонија", "Индустриска зона"]
RISK_ORDER = R["classes"]


def best_baseline(cv):
    others = {k: v for k, v in cv.items() if not k.startswith("DQN") and k != "Мнозинска класа"}
    name = max(others, key=lambda k: others[k]["macro_f1"][0])
    return name, others[name]


bR_name, bR = best_baseline(cvR)
bS_name, bS = best_baseline(cvS)
rank_dqn_R = sorted(cvR, key=lambda k: -cvR[k]["macro_f1"][0]).index(DQN) + 1
rank_dqn_S = sorted(cvS, key=lambda k: -cvS[k]["macro_f1"][0]).index(DQN) + 1
topR = R["importance_top3"]
topS = S["importance_top3"]
spR = R["importance_rank_spearman"]
spS = S["importance_rank_spearman"]
wfR, wfS = R["waterfall_sample"], S["waterfall_sample"]
cfg = M["dqn_config"]
folds_r = pd.read_csv(TAB / "cv_folds_risk.csv")
dqn_time = folds_r[folds_r["model"] == DQN]["time_s"].mean()

# ============================================================================ АПСТРАКТ
H1("АПСТРАКТ", center=True, page_break=True)
P(f"Загадувањето на почвата со тешки метали е сериозна закана за здравјето и екосистемите, особено "
  f"во урбани средини. Во овој проект детекцијата на загадување е формулирана како проблем на "
  f"длабоко принудно учење: агент базиран на Double DQN ги разгледува примероците почва еден по еден "
  f"(концентрации на Cu, Zn, Ni, Pb, Cr, Cd, As и Hg) и добива награда кога точно ќе го определи "
  f"нивото на потенцијален еколошки ризик или изворот на загадување (парк, депонија, индустриска "
  f"зона). Наградата е пондерирана според зачестеноста на класите за да се надмине нерамнотежата. "
  f"Искористени се {M['n_samples']} реални примероци од Гуангжу, Кина. Со анализа на главни компоненти "
  f"и корелации се откриени три групи извори, а Cd и Hg носат {er['Cd'] + er['Hg']:.0f}% од "
  f"вкупниот еколошки ризик. Агентот постигнува macro-F1 од {cvR[DQN]['macro_f1'][0]:.2f} за нивото на "
  f"ризик и {cvS[DQN]['macro_f1'][0]:.2f} за изворот (5-кратна крос-валидација), споредливо со "
  f"надгледуваните модели. Одлуките на агентот се објаснети со SHAP, пермутациска важност и "
  f"дрво-сурогат; објаснувањата ги издвојуваат истите метали како и доменските индекси, што "
  f"покажува дека агентот учи физички смислени обрасци.")
P("**Клучни зборови:** принудно учење, длабока Q-мрежа, објаснувачка вештачка интелигенција, SHAP, "
  "загадување на почва, тешки метали, препознавање на облици.", indent=False)

# ============================================================================ ОЗНАКИ
H1("ЛИСТА НА КОРИСТЕНИ ОЗНАКИ", center=True, page_break=True)
symbols = [
    ("s, s,,t,,", "состојба (примерок почва) во чекор t", "state at step t"),
    ("a, a,,t,,", "акција (доделена класа)", "action (assigned class)"),
    ("r,,t,,", "награда во чекор t", "reward at step t"),
    ("S, A", "простор на состојби, простор на акции", "state space, action space"),
    ("π(a|s)", "политика на агентот", "policy"),
    ("G,,t,,", "кумулативен (дисконтиран) поврат", "discounted return"),
    ("γ", "фактор на дисконтирање", "discount factor"),
    ("α", "стапка на учење", "learning rate"),
    ("ε", "веројатност за истражување (ε-алчна политика)", "exploration rate (ε-greedy)"),
    ("Q(s, a)", "функција на вредност на акција", "action-value function"),
    ("θ, θ^^−^^", "параметри на Q-мрежата и на целната мрежа", "online / target network parameters"),
    ("w,,c,,", "тежина на наградата за класа c", "class reward weight"),
    ("C,,i,,", "измерена концентрација на метал i (mg/kg)", "measured concentration"),
    ("B,,i,,", "позадинска (природна) концентрација на метал i", "geochemical background value"),
    ("PI,,i,,", "единечен индекс на загадување", "single pollution index"),
    ("I,,geo,,", "геоакумулациски индекс", "geo-accumulation index"),
    ("T,,r,,^^i^^", "фактор на токсичен одговор", "toxic response factor"),
    ("E,,r,,^^i^^", "единечен потенцијален еколошки ризик", "single ecological risk factor"),
    ("RI", "индекс на потенцијален еколошки ризик", "potential ecological risk index"),
    ("φ,,i,,", "SHAP (Шеплиева) вредност на влезот i", "SHAP (Shapley) value of feature i"),
    ("ρ", "Спирманов коефициент на корелација", "Spearman correlation coefficient"),
]
make_table(["Ознака", "Значење на македонски јазик", "Значење на англиски јазик"],
           [list(s) for s in symbols], [2.6, 7.2, 6.2], size=10,
           align=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT])

H1("СПИСОК НА СЛИКИ", center=True, page_break=True)
fig_anchor = P("", indent=False)
H1("СПИСОК НА ТАБЕЛИ", center=True, page_break=True)
tab_anchor = P("", indent=False)

H1("СПИСОК НА СКРАТЕНИЦИ", center=True, page_break=True)
abbr = [
    ("ВИ / AI", "Artificial Intelligence", "Вештачка интелигенција"),
    ("RL", "Reinforcement Learning", "Принудно учење"),
    ("DRL", "Deep Reinforcement Learning", "Длабоко принудно учење"),
    ("MDP", "Markov Decision Process", "Марковски процес на одлучување"),
    ("DQN", "Deep Q-Network", "Длабока Q-мрежа"),
    ("DDQN", "Double Deep Q-Network", "Двојна длабока Q-мрежа"),
    ("TD", "Temporal Difference", "Временска разлика"),
    ("XAI", "Explainable Artificial Intelligence", "Објаснувачка вештачка интелигенција"),
    ("SHAP", "SHapley Additive exPlanations", "Адитивни објаснувања со Шеплиеви вредности"),
    ("LIME", "Local Interpretable Model-agnostic Explanations", "Локални интерпретабилни објаснувања"),
    ("MLP", "Multilayer Perceptron", "Повеќеслоен перцептрон"),
    ("ReLU", "Rectified Linear Unit", "Исправена линеарна единица"),
    ("Adam", "Adaptive Moment Estimation", "Адаптивна проценка на моменти"),
    ("SVM", "Support Vector Machine", "Машина со потпорни вектори"),
    ("RF", "Random Forest", "Случајна шума"),
    ("PCA", "Principal Component Analysis", "Анализа на главни компоненти"),
    ("CV", "Cross-Validation", "Крос-валидација"),
    ("F1", "F1 score", "F1 мерка (хармониска средина на прецизност и одзив)"),
    ("PI", "Pollution Index", "Индекс на загадување"),
    ("NIPI", "Nemerow Integrated Pollution Index", "Немеров интегриран индекс на загадување"),
    ("Igeo", "Geo-accumulation Index", "Геоакумулациски индекс"),
    ("RI", "Potential Ecological Risk Index", "Индекс на потенцијален еколошки ризик"),
    ("DL", "Detection Limit", "Граница на детекција"),
]
make_table(["Кратенка", "На англиски јазик", "На македонски јазик"], [list(a) for a in abbr],
           [2.4, 6.6, 7.0], size=10, bold_first_col=True,
           align=[WD_ALIGN_PARAGRAPH.LEFT] * 3)

H1("С О Д Р Ж И Н А", center=True, page_break=True, toc=False)
toc_anchor = P("", indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)

# ============================================================================ 1. ВОВЕД
chapter[0] = 1
H1("1. ВОВЕД")
P("Почвата е основен природен ресурс: врз неа се одгледува храната, таа ја филтрира водата и е "
  "живеалиште на голем број организми. Индустријализацијата и урбанизацијата внесуваат во почвата "
  "тешки метали како кадмиум (Cd), жива (Hg), олово (Pb), арсен (As), хром (Cr), бакар (Cu), цинк "
  "(Zn) и никел (Ni). За разлика од органските загадувачи, металите не се разградуваат: тие се "
  "акумулираат со децении, преминуваат во растенијата и подземните води и преку синџирот на исхрана "
  "стигнуваат до човекот. Посебно се чувствителни урбаните почви во паркови и игралишта, каде децата "
  "се во директен контакт со почвата.")
P("Класичната проценка на загадувањето се заснова на лабораториска анализа и на фиксни индекси, "
  "како геоакумулацискиот индекс, Немеровиот индекс и индексот на потенцијален еколошки ризик. "
  "Индексите се јасни и стандардизирани, но не откриваат сами по себе //од каде// доаѓа загадувањето "
  "и не се приспособуваат на нови податоци. Методите на машинско учење можат да научат сложени обрасци "
  "од податоците, но најчесто се „црни кутии“. Кога одлуката се однесува на здравје, санација на "
  "земјиште или затворање на локација, не е доволно моделот да е точен; мора да може да се објасни.")

H2("1.1 Цел на проектот")
P("Целта на проектот е да се изгради систем за детекција на загадување на почвата кој учи со "
  "длабоко принудно учење (DRL) и чии одлуки се објаснети со методи на објаснувачка вештачка "
  "интелигенција (XAI). Конкретните цели се:")
numbered([
    "да се проучи проблематиката на загадување на почвата со тешки метали и доменот каде што се применува;",
    "да се пронајде реална база на податоци и во неа да се откријат обрасците: кои метали ја загадуваат "
    "почвата, кои метали имаат заедничко потекло и по што се разликуваат различните извори;",
    "задачата за детекција да се формулира како Марковски процес на одлучување и да се реализира "
    "агент со длабока Q-мрежа (Double DQN);",
    "агентот да се евалуира и спореди со класични надгледувани модели;",
    "одлуките на агентот да се објаснат со SHAP, пермутациска важност и дрво-сурогат и да се провери "
    "дали објаснувањата се согласуваат со доменското знаење.",
])
H2("1.2 Структура на документацијата")
P("Во второто поглавје е даден преглед на моменталната состојба во областа. Третото поглавје ја "
  "дава теоретската подлога: принудно учење, Q-учење, длабоки Q-мрежи, формулацијата на "
  "класификацијата како MDP, методите на XAI и индексите на загадување. Во четвртото поглавје е "
  "опишана базата и се прикажани обрасците откриени во неа. Петтото поглавје ја опишува "
  "имплементацијата и резултатите, вклучително и објаснувањата на агентот. На крајот се дадени "
  "заклучокот, литературата и прилозите со изворниот код.")

# ============================================================================ 2. МОМЕНТАЛНА СОСТОЈБА
chapter[0] = 2
H1("2. МОМЕНТАЛНА СОСТОЈБА")
H2("2.1 Проценка на загадување на почвата со тешки метали")
P("Стандардниот пристап за проценка на загадувањето ги споредува измерените концентрации со "
  "природните (позадинските) вредности на регионот. Müller [16] го воведува геоакумулацискиот "
  "индекс I,,geo,,, а Håkanson [15] индексот на потенцијален еколошки ризик RI, кој покрај "
  "збогатувањето ја зема предвид и токсичноста на секој метал. За изворите на загадување најчесто се "
  "користат мултиваријантни статистички методи: корелациска анализа, анализа на главни компоненти "
  "(PCA) и кластерирање. Металите со заедничко антропогено потекло (на пр. индустрија или сообраќај) "
  "се појавуваат заедно и се групираат во иста компонента.")
P("Zhou и соработниците [17] ги анализирале урбаните почви на Гуангжу (паркови, околина на "
  "депонијата Likeng и индустриската зона Huangpu) со четири индекси на загадување и со RI. Тие "
  "заклучуваат дека Cd, Hg, Zn и As се главни загадувачи, дека еколошкиот ризик го носат главно "
  "Cd и Hg, и дека, спротивно на очекувањата, почвата околу депонијата е помалку загадена од "
  "почвата во парковите. Податоците од оваа студија се јавно достапни [18] и се користат во овој проект.")
H2("2.2 Машинско учење за загадување на почвата")
P("Во последната деценија моделите на машинско учење, како случајни шуми, машини со потпорни "
  "вектори и невронски мрежи, се користат за предвидување на концентрациите на метали од "
  "далечинска детекција, спектроскопија и помошни променливи (тип на земјиште, оддалеченост од "
  "индустрија). Сè почесто се користи и SHAP за да се покаже кои фактори влијаат врз "
  "предвидувањето. Примените на принудното учење во овој домен се ретки. Zhao, Wei и Wen [19] "
  "користат подобрена длабока Q-мрежа за предвидување на содржината на тешки метали во почва, но "
  "без компонента за објаснување.")
H2("2.3 Длабоко принудно учење")
P("Принудното учење е техника на машинско учење во која агентот учи преку интеракција со "
  "околината, со цел да ја максимизира кумулативната награда [1, 4]. Класичното Q-учење [8] користи "
  "табела на вредности, што е невозможно кога состојбите се континуирани. Mnih и соработниците [5] "
  "ја воведуваат длабоката Q-мрежа (DQN), која Q-функцијата ја апроксимира со невронска мрежа и ја "
  "стабилизира со меморија за повторување и целна мрежа; DQN достигнува ниво на човек на 49 игри "
  "Atari директно од пикселите. Van Hasselt и соработниците [7] покажуваат дека DQN систематски ги "
  "преценува Q-вредностите и предлагаат Double DQN. Прегледот на Plaat [3] ги систематизира "
  "методите базирани на вредност, на политика и на модел.")
P("DRL се применува и надвор од игрите и роботиката. Lin, Chen и Qi [9] ја формулираат "
  "класификацијата како низа одлуки: агентот добива примерок, избира класа и добива награда, при "
  "што наградата за ретките класи е поголема. Нивниот метод (DQNimb) постигнува подобри резултати "
  "од класичните техники за нерамнотежни податоци. Оваа формулација е основа на агентот во проектот, "
  "бидејќи и податоците за почва се нерамнотежни (на пр. малку примероци со низок ризик).")
H2("2.4 Објаснувачка вештачка интелигенција и објаснувачко принудно учење")
P("Методите на XAI се делат на внатрешно интерпретабилни модели (линеарни модели, плитки дрва) и "
  "пост-хок објаснувања на веќе научен модел. Најкористени пост-хок методи се LIME [11] и SHAP [10]; "
  "SHAP се темели на Шеплиевите вредности од теоријата на игри и има брза варијанта за модели "
  "базирани на дрва [21]. Кај принудното учење објаснувањата се уште потешки, бидејќи одлуките "
  "зависат и од идните награди. Прегледите на Puiutta и Veith [13] и Heuillet и соработниците [14] "
  "ги групираат пристапите на објаснувања на влезовите (на пр. SHAP врз Q-вредностите), "
  "дестилација на политиката во интерпретабилен модел [22] и објаснувања преку наградата.")
P("Во достапната литература не е пронајдена работа која ги комбинира длабокото принудно учење и "
  "објаснувачката ВИ за детекција на загадување на почвата. Овој проект ја пополнува таа празнина: "
  "го применува DQN пристапот на Lin и соработниците [9] врз реални податоци за почва и го објаснува "
  "агентот со три комплементарни XAI методи.")

# ============================================================================ 3. ТЕОРЕТСКА ПОДЛОГА
chapter[0] = 3
H1("3. ТЕОРЕТСКА ПОДЛОГА")
H2("3.1 Принудно учење и Марковски процес на одлучување")
P("Принудното учење е учење насочено кон целта и водено од интеракцијата со околината: учење што "
  "да се направи, односно како да се пресликаат состојбите во акции, со цел да се максимизира "
  "нумеричкиот сигнал на наградата [4]. Онај што учи и донесува одлуки се нарекува **агент**, а сè "
  "со што тој комуницира се нарекува **околина**. Во секој временски чекор t агентот ја набљудува "
  "состојбата s,,t,, ∈ S, избира акција a,,t,, ∈ A, а околината враќа награда r,,t+1,, и нова "
  "состојба s,,t+1,,. Покрај агентот и околината, системот на принудно учење има четири главни "
  "елементи: политика, функција на награда, функција на вредност и (по избор) модел на околината [1, 4].")
P("Формално, проблемот се опишува со Марковски процес на одлучување (MDP), петорка (S, A, P, R, γ), "
  "каде P(s'|s, a) се веројатностите на премин, R е функцијата на награда, а γ ∈ [0, 1] е факторот "
  "на дисконтирање. Политиката π(a|s) ја дава веројатноста агентот да избере акција a во состојба s. "
  "Целта на агентот е да го максимизира очекуваниот дисконтиран поврат:")
eqn("G,,t,, = r,,t+1,, + γ r,,t+2,, + γ^^2^^ r,,t+3,, + … = Σ,,k=0,,^^∞^^ γ^^k^^ r,,t+k+1,,")
H2("3.2 Функции на вредност и Белманова равенка")
P("Функцијата на вредност на акција Q^^π^^(s, a) го дава очекуваниот поврат ако агентот во "
  "состојба s ја преземе акцијата a и потоа ја следи политиката π. Оптималната функција Q* ја "
  "задоволува Белмановата равенка на оптималност:")
eq_bellman = eqn("Q*(s, a) = E[ r,,t+1,, + γ max,,a',, Q*(s,,t+1,,, a') | s,,t,, = s, a,,t,, = a ]")
P("Кога Q* е позната, оптималната политика е алчна: во секоја состојба се избира акцијата со "
  "најголема Q-вредност. Агентот мора да ги балансира **истражувањето** (пробување нови акции) и "
  "**искористувањето** (избор на најдобрата позната акција). Во проектот се користи ε-алчна "
  "политика: со веројатност ε се избира случајна акција, а инаку алчната, при што ε линеарно опаѓа "
  "од 1,0 на 0,05.")
H2("3.3 Q-учење")
P("Q-учењето [8] е алгоритам на временска разлика (TD) без модел на околината. По секој премин "
  "(s, a, r, s') вредноста се поправа кон TD-целта:")
eqn("Q(s, a) ← Q(s, a) + α [ r + γ max,,a',, Q(s', a') − Q(s, a) ]")
P("Табеларното Q-учење конвергира кон Q* ако секој пар (s, a) се посетува доволно често. Кај "
  "континуирани состојби, како векторот од осум концентрации на метали, табела не е можна, па "
  "Q-функцијата мора да се апроксимира.")
H2("3.4 Длабока Q-мрежа и Double DQN")
P("Кај DQN [5] Q-функцијата се апроксимира со невронска мрежа Q(s, a; θ) која на влез ја прима "
  "состојбата, а на излез дава по една Q-вредност за секоја акција. Повеќеслојниот перцептрон со "
  "нелинеарни активациски функции е универзален апроксиматор и се тренира со пропагација на грешката "
  "наназад [2]. Параметрите θ се учат со минимизација на грешката меѓу предвидената вредност и TD-целта:")
eqn("L(θ) = E,,(s,a,r,s')~D,, [ ℓ( y − Q(s, a; θ) ) ],   y = r + γ max,,a',, Q(s', a'; θ^^−^^)")
P("каде ℓ е Huber загубата, D е **меморијата за повторување** (experience replay) [24], а θ^^−^^ "
  "се параметрите на **целната мрежа**, кои се копираат од θ на секои C чекори. Меморијата ја "
  "раскинува корелацијата меѓу последователните искуства, а целната мрежа ја стабилизира целта. "
  "Бидејќи истата мрежа и ја избира и ја проценува најдобрата акција, DQN ги преценува вредностите. "
  "Double DQN [7] ги раздвојува овие две улоги:")
eqn("y,,DDQN,, = r + γ Q( s', argmax,,a',, Q(s', a'; θ); θ^^−^^ )")
P("Мрежата се оптимизира со алгоритамот Adam, кој за секој параметар одржува адаптивна стапка на "
  "учење врз основа на првиот и вториот момент на градиентите.")
H2("3.5 Класификацијата како Марковски процес на одлучување")
P("Според Lin и соработниците [9], класификацијата може да се гледа како игра во која агентот "
  "последователно добива примероци и за секој избира класа (Сл. 3.1). Во проектот:")
bullet("**состојба** s,,t,, е векторот од log,,10,, концентрациите на осумте метали во еден примерок, стандардизиран;")
bullet("**акција** a,,t,, ∈ {0, …, K−1} е класата што агентот ја доделува (ниво на ризик или извор);")
bullet("**награда** е позитивна ако класата е точна и негативна ако е погрешна, пондерирана според класата;")
bullet("**епизода** е еден поминок низ измешаното множество за тренирање.")
eqn("r,,t,, = +w,,y,,  ако a,,t,, = y,,t,,;   r,,t,, = −w,,y,,  ако a,,t,, ≠ y,,t,,;   w,,c,, = n,,min,, / n,,c,,")
P("каде y,,t,, е вистинската класа, n,,c,, е бројот на примероци од класата c, а n,,min,, бројот "
  "во најретката класа. Така грешката кај ретка класа (на пр. „низок ризик“) носи поголема казна, "
  "што агентот го тера да не ги игнорира малите класи.")
FIGURE(FIG / "00_mdp_diagram.png", "Класификацијата на примероци почва како интеракција агент – околина", 13.5)
P("Важно својство на оваа формулација е што следната состојба не зависи од акцијата: следниот "
  "примерок е ист без разлика која класа ја избрал агентот. Затоа членот γ·max Q(s', a') е ист "
  "за сите акции и не влијае врз изборот. Ако P(c|s) е веројатноста примерокот s да припаѓа на "
  "класата c, очекуваната непосредна награда е:")
eq_bayes = eqn("E[r | s, a] = w,,a,, P(a|s) − Σ,,c≠a,, w,,c,, P(c|s) = 2 w,,a,, P(a|s) − Σ,,c,, w,,c,, P(c|s)")
P(f"Последниот член не зависи од a, па оптималната алчна политика е argmax,,a,, w,,a,, P(a|s). "
  f"Со други зборови, агентот кој ќе ја научи Q* се однесува како **Баесов класификатор чувствителен "
  f"на трошоци**, со тежини w,,c,,. Затоа во проектот се користи мал фактор на дисконтирање "
  f"γ = {cfg['gamma']}, како кај Lin и соработниците [9]. Предноста на RL формулацијата е што "
  f"функцијата на награда може слободно да се менува (на пр. поголема казна ако се пропушти "
  f"високоризична почва) без да се менува алгоритмот за учење.")
H2("3.6 Објаснувачка вештачка интелигенција")
P("**SHAP** [10] го објаснува излезот f(x) на модел како збир од придонесите на влезовите. "
  "Придонесот φ,,i,, на влезот i е неговата Шеплиева вредност, односно просечниот маргинален придонес "
  "на i во сите можни подмножества S од останатите влезови F:")
eqn("φ,,i,, = Σ,,S ⊆ F∖{i},, [ |S|! (|F| − |S| − 1)! / |F|! ] · [ f(S ∪ {i}) − f(S) ]")
eqn("f(x) = φ,,0,, + Σ,,i=1,,^^M^^ φ,,i,,")
P("каде φ,,0,, е просечниот излез на моделот. Во проектот f е Q-вредноста на една акција, па φ,,i,, "
  "покажува колку концентрацијата на металот i ја зголемува или намалува „желбата“ на агентот да "
  "ја избере таа класа. Се користи Kernel SHAP, кој важи за кој било модел и ги апроксимира "
  "Шеплиевите вредности со пондерирана линеарна регресија. Тој претпоставува независни влезови, "
  "што треба да се има предвид кога металите се силно корелирани.")
P("**Пермутациската важност** [12] го мери падот на перформансите кога вредностите на еден влез "
  "случајно ќе се измешаат, со што се раскинува неговата врска со класата:")
eqn("I,,j,, = F1(X, y) − (1/K) Σ,,k=1,,^^K^^ F1(X,,π_k(j),,, y)")
P("**Дрвото-сурогат** (дестилација на политиката [22]) е плитко дрво на одлуки кое учи да ги "
  "имитира акциите на агентот, а не вистинските класи. Колку е добро објаснувањето се мери со "
  "**верноста** (fidelity), процентот на примероци каде дрвото и агентот се согласуваат. Праговите "
  "во дрвото се враќаат во mg/kg, па политиката се чита како правила од типот „ако Hg > 0,8 mg/kg, "
  "тогаш многу висок ризик“.")
H2("3.7 Индекси на загадување на почвата")
P("Единечниот индекс на загадување го споредува измереното C,,i,, со позадинската вредност B,,i,,, "
  "а геоакумулацискиот индекс [16] користи фактор 1,5 за природните варијации:")
eqn("PI,,i,, = C,,i,, / B,,i,,,     I,,geo,, = log,,2,, ( C,,i,, / 1,5 B,,i,, )")
P("Немеровиот интегриран индекс ги комбинира просечниот и максималниот PI, а индексот на "
  "потенцијален еколошки ризик [15] го множи PI со факторот на токсичен одговор T,,r,,^^i^^ "
  "(Cd = 30, Hg = 40, As = 10, Cu = Pb = Ni = 5, Cr = 2, Zn = 1) [15, 20]:")
eqn("NIPI = √[ (PI,,ср,,^^2^^ + PI,,max,,^^2^^) / 2 ],     E,,r,,^^i^^ = T,,r,,^^i^^ · PI,,i,,,     RI = Σ,,i,, E,,r,,^^i^^")
TABLE("Класи на еколошки ризик според Håkanson [15]",
      ["Ниво на ризик", "E,,r,,^^i^^ (еден метал)", "RI (вкупно)"],
      [["Низок", "< 40", "< 150"], ["Умерен", "40 – 80", "150 – 300"],
       ["Значителен", "80 – 160", "300 – 600"], ["Висок", "160 – 320", "≥ 600 (многу висок)"],
       ["Многу висок", "≥ 320", "–"]],
      [4.5, 4.5, 4.5], size=10, align=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 2)
P("Класите на RI се користат како цел за првата задача на агентот: детекција на нивото на "
  "еколошки ризик во четири класи.")

# ============================================================================ 4. ПОДАТОЦИ И ОБРАСЦИ
chapter[0] = 4
H1("4. ПОДАТОЦИ И ОТКРИВАЊЕ НА ОБРАСЦИ ВО БАЗАТА")
H2("4.1 Опис на базата на податоци")
P(f"Се користи јавната база на Zhou и соработниците [17, 18], објавена на Mendeley Data. Таа содржи "
  f"{M['n_samples']} примероци површинска почва од градот Гуангжу во Јужна Кина, од три типа "
  f"локации, во кои се измерени концентрациите (mg/kg) на осум тешки метали: Cu, Zn, Ni, Pb, Cr, "
  f"Cd, As и Hg (Табела 4.1).")
TABLE("Број на примероци по тип на локација и ниво на еколошки ризик",
      ["Локација", *RISK_ORDER, "Вкупно"],
      [[s, *[int(risk_by_site.loc[s, r]) for r in RISK_ORDER], int(sites[s])] for s in SITE_ORDER]
      + [["Вкупно", *[int(risk_dist[r]) for r in RISK_ORDER], M["n_samples"]]],
      [3.6, 2.2, 2.2, 2.4, 2.6, 2.0], size=10, bold_first_col=True,
      align=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 5)
P("Како позадински вредности се користат природните концентрации на елементите во почвите на "
  "провинцијата Гуангдонг [23], а факторите на токсичност се од Håkanson [15] и Xu и "
  "соработниците [20] (Табела 4.2).")
TABLE("Позадински вредности за Гуангдонг и фактори на токсичен одговор",
      ["", *METALS],
      [["B,,i,, (mg/kg)", *[f"{M['background_mgkg'][m]:g}" for m in METALS]],
       ["T,,r,,^^i^^", "5", "1", "5", "5", "2", "30", "10", "40"]],
      [3.2] + [1.6] * 8, size=10, bold_first_col=True,
      align=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 8)
H2("4.2 Претпроцесирање")
bullet("Од секој лист во Excel датотеката се отстранети редовите со збирна статистика (Ave, Std, CV, min, max).")
bullet("Две вредности под границата на детекција (по една за Cd и Hg, запишани како 0,00001) се "
       "заменети со половина од најмалата измерена вредност за тој метал (DL/2).")
bullet("Концентрациите се многу асиметрични (коефициент на варијација над 250% за Cd), па за "
       "моделите се користи log,,10,, трансформација.")
bullet("Стандардизацијата се пресметува само врз множеството за тренирање во секое преклопување, "
       "за да нема протекување на информации од тест множеството.")
H2("4.3 Колку е загадена почвата?")
P("На Сл. 4.1 е прикажан односот на концентрациите со позадинската вредност за секој метал и тип "
  "на локација. Вредностите над испрекинатата линија значат збогатување во однос на природната "
  "состојба.")
FIGURE(FIG / "01_pi_boxplot.png", "Единечен индекс на загадување PI по метал и тип на локација (логаритамска скала)")
TABLE("Медијана на концентрациите (mg/kg) и процент на примероци над позадинската вредност",
      ["Локација", *METALS],
      sum(([[s, *[f"{medians.loc[s, m]:.3g}" for m in METALS]],
            ["   % > B,,i,,", *[f"{exceed.loc[s, m]:.0f}%" for m in METALS]]] for s in SITE_ORDER), []),
      [3.2] + [1.6] * 8, size=9.5, align=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 8)
ind, park, land = "Индустриска зона", "Парк", "Депонија"
P(f"Индустриската зона има највисоки концентрации на Cu, Zn, Pb и Cd: сите примероци се над "
  f"позадинската вредност за Zn, Pb и Cd, а медијаната на Cd ({medians.loc[ind, 'Cd']:.2f} mg/kg) е "
  f"околу {medians.loc[ind, 'Cd'] / M['background_mgkg']['Cd']:.0f} пати поголема од природната. "
  f"Парковите се издвојуваат по живата: {exceed.loc[park, 'Hg']:.0f}% од примероците се над "
  f"позадината, а медијаната ({medians.loc[park, 'Hg']:.2f} mg/kg) е највисока од трите локации. "
  f"Околината на депонијата е најмалку загадена, освен по As, каде {exceed.loc[land, 'As']:.0f}% "
  f"од примероците ја надминуваат позадинската вредност. Хромот и никелот се најблиску до природните "
  f"вредности, што укажува на претежно геогено потекло.")
H2("4.4 Корелации и групи на метали")
P("Металите кои потекнуваат од ист извор обично се јавуваат заедно. Сл. 4.2 ја прикажува "
  "Спирмановата корелација, а Сл. 4.3 хиерархиското групирање на металите со растојание 1 − ρ.")
FIGURE(FIG / "02_correlation.png", "Спирманова корелација меѓу концентрациите на металите", 11)
FIGURE(FIG / "03_metal_dendrogram.png", "Хиерархиско групирање на металите (просечно поврзување, растојание 1 − ρ)", 11)
P(f"Се издвојуваат три групи. Првата ја сочинуваат Zn, Cd и Cu (ρ(Zn, Cd) = {rho.loc['Zn', 'Cd']:.2f}, "
  f"ρ(Cu, Zn) = {rho.loc['Cu', 'Zn']:.2f}), со Pb во близина, што е типичен потпис на индустриски и "
  f"сообраќаен извор. Втората група се Ni и Cr (ρ = {rho.loc['Ni', 'Cr']:.2f}), кои потекнуваат "
  f"главно од матичната карпа. Арсенот и живата речиси не се корелирани со другите метали "
  f"(|ρ| ≤ {max(rho.loc['As'].drop('As').abs().max(), rho.loc['Hg'].drop('Hg').abs().max()):.2f}), "
  f"што значи дека имаат посебни извори; за живата во урбани почви во литературата најчесто се "
  f"наведува атмосферско таложење од согорување јаглен.")
H2("4.5 Анализа на главни компоненти и анализа на изворите")
FIGURE(FIG / "04_pca_biplot.png", "PCA биплот: примероци обоени според локацијата и оптоварувања на металите", 13)
TABLE("Оптоварувања на првите три главни компоненти",
      ["Метал", f"PC1 ({pca_ev[0]:.0%})", f"PC2 ({pca_ev[1]:.0%})", f"PC3 ({pca_ev[2]:.0%})"],
      [[m, *[f"{loadings.loc[m, c]:+.2f}" for c in ["PC1", "PC2", "PC3"]]] for m in METALS],
      [2.5, 3, 3, 3], size=10, bold_first_col=True, align=[WD_ALIGN_PARAGRAPH.CENTER] * 4)
P(f"Првата компонента објаснува {pca_ev[0]:.0%} од варијансата и има сличен позитивен товар на Cu, "
  f"Zn, Ni, Pb, Cr и Cd. Таа е „општ антропоген фактор“ и ги поместува индустриските примероци "
  f"надесно во биплотот. Втората компонента ({pca_ev[1]:.0%}) ги спротивставува As "
  f"({loadings.loc['As', 'PC2']:+.2f}) и групата Hg–Cd; по неа нагоре се издвојуваат примероците "
  f"од депонијата со повисок арсен. Третата компонента ({pca_ev[2]:.0%}) е речиси чиста жива "
  f"({loadings.loc['Hg', 'PC3']:+.2f}). Ова ги потврдува трите групи извори од корелациската анализа.")
P(f"За да се провери дали локациите можат да се откријат без надзор, примероците се групирани во три "
  f"кластери со алгоритмот k-средини. Прилагодениот Рандов индекс меѓу кластерите и вистинските "
  f"локации е само {M['kmeans_ari_vs_site']:.2f}: кластерите го следат //интензитетот// на "
  f"загадување, а не типот на изворот. Разликата меѓу изворите е во //односите// меѓу металите, што "
  f"е мотивација за модел кој учи од означени примери, во овој случај DRL агент.")
H2("4.6 Кој метал го носи еколошкиот ризик?")
FIGURE(FIG / "05_er_share.png", "Просечен удел на секој метал во индексот на еколошки ризик RI, по локација")
P(f"Иако Zn и Pb имаат највисоки концентрации, еколошкиот ризик е доминиран од Cd "
  f"({er['Cd']:.1f}% од вкупниот RI) и Hg ({er['Hg']:.1f}%), бидејќи нивните фактори на "
  f"токсичност се 30 и 40. Во парковите доминира живата, во индустриската зона кадмиумот, а кај "
  f"депонијата значаен удел има и арсенот. Медијаната на RI е {medians.loc[ind, 'RI']:.0f} во "
  f"индустриската зона, {medians.loc[park, 'RI']:.0f} во парковите и само "
  f"{medians.loc[land, 'RI']:.0f} кај депонијата, што се совпаѓа со наодот на Zhou и "
  f"соработниците [17]. Овие доменски заклучоци подоцна служат како „вистина“ за проверка на "
  f"објаснувањата на агентот.")

# ============================================================================ 5. ИМПЛЕМЕНТАЦИЈА И РЕЗУЛТАТИ
chapter[0] = 5
H1("5. ИМПЛЕМЕНТАЦИЈА И РЕЗУЛТАТИ")
H2("5.1 Архитектура на системот")
P("Системот е реализиран во Python. Длабоката Q-мрежа, оптимизаторот Adam, меморијата за "
  "повторување и Double DQN агентот се имплементирани од нула во NumPy, без готови библиотеки за "
  "принудно учење, за секој чекор од алгоритмот да биде видлив. За базните модели и метриките се "
  "користи scikit-learn [25], а за објаснувањата библиотеката SHAP. Целиот експеримент се стартува "
  "со една команда и е репродуцибилен (фиксирани семиња). Структурата на кодот е дадена во Прилог 1.")
FIGURE(FIG / "00_pipeline.png", "Архитектура на системот за детекција на загадување на почвата")
H2("5.2 Задачи, околина и функција на награда")
P("Агентот се тренира за две задачи:")
bullet(f"**Задача 1: детекција на ниво на еколошки ризик**, со четири класи ({', '.join(RISK_ORDER)}). "
       f"Ознаките се добиени од RI (Табела 3.1), па задачата проверува дали агентот, гледајќи ги само "
       f"концентрациите, ќе ја открие експертската логика на индексот.")
bullet(f"**Задача 2: препознавање на изворот на загадување**, со три класи ({', '.join(SITE_ORDER)}). "
       f"Не постои формула за оваа задача, па агентот мора сам да го научи „отпечатокот“ на секој извор.")
P("Околината (класа SoilClassificationEnv) на почетокот на секоја епизода ги меша примероците за "
  "тренирање и ги подава еден по еден. Тежините на наградата w,,c,, = n,,min,, / n,,c,, се "
  "пресметуваат од множеството за тренирање; на пример, кај задачата 1 најретката класа „Низок“ "
  "има тежина 1, а најчестата класа „Многу висок“ околу 0,23.")
H2("5.3 DQN агент")
P("Q-мрежата е повеќеслоен перцептрон со осум влеза, два скриени слоја од по 64 неврони со ReLU "
  "активација и K линеарни излези, по еден за секоја класа. Во секој чекор агентот избира акција со "
  "ε-алчна политика, преминот се зачувува во меморијата, а мрежата се ажурира со мини-серија од "
  "64 случајни премини со Double DQN целта (равенка 3.5). Хиперпараметрите се дадени во Табела 5.1, "
  "а клучниот дел од кодот во Прилог 3.")
TABLE("Хиперпараметри на DQN агентот",
      ["Параметар", "Вредност"],
      [["Архитектура на Q-мрежата", f"8 – {cfg['hidden'][0] if isinstance(cfg['hidden'], list) else 64} – 64 – K, ReLU"],
       ["Оптимизатор / стапка на учење", f"Adam, α = {cfg['lr']}"],
       ["Функција на загуба", f"Huber, δ = {cfg['huber_delta']}"],
       ["Фактор на дисконтирање γ", str(cfg["gamma"])],
       ["Големина на мини-серија", str(cfg["batch_size"])],
       ["Капацитет на меморијата за повторување", f"{cfg['buffer_size']:,}".replace(",", " ")],
       ["Број на епизоди", str(cfg["episodes"])],
       ["ε (истражување)", f"{cfg['eps_start']} → {cfg['eps_end']}, линеарно во првите {cfg['eps_decay_frac']:.0%} чекори"],
       ["Ажурирање на целната мрежа", f"на секои {cfg['target_update']} чекори"],
       ["Варијанта", "Double DQN"]],
      [7.5, 7.5], size=10, align=[WD_ALIGN_PARAGRAPH.LEFT] * 2)
H2("5.4 Методологија на евалуација")
P("Перформансите се проценуваат со стратификувана 5-кратна крос-валидација: во секое "
  "преклопување агентот и базните модели се тренираат на 80% и се тестираат на 20% од примероците. "
  "Бидејќи класите се нерамнотежни, покрај точноста се користат балансираната точност (просечен "
  "одзив по класа) и **macro-F1** (просечна F1 мерка по класа), која е главната метрика. Агентот се "
  "споредува со пет базни модели: мнозинска класа, логистичка регресија, SVM со RBF јадро, случајна "
  "шума и надгледуван MLP со иста архитектура како Q-мрежата. За објаснувањата се тренира еден "
  "финален агент на фиксна поделба 80/20.")


def cv_rows(cv):
    order = sorted(cv, key=lambda k: -cv[k]["macro_f1"][0])
    return [[k, pm(cv[k]["accuracy"]), pm(cv[k]["balanced_accuracy"]), pm(cv[k]["macro_f1"])] for k in order]


H2("5.5 Резултати: детекција на нивото на еколошки ризик")
TABLE("Резултати од 5-кратна крос-валидација за задачата 1 (средина ± стандардна девијација)",
      ["Модел", "Точност", "Балансирана точност", "Macro-F1"], cv_rows(cvR),
      [5.2, 3.4, 3.8, 3.4], size=10, align=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 3)
FIGURE(FIG / "risk_06_model_comparison.png", "Споредба на моделите за нивото на еколошки ризик (macro-F1)", 14)
P(f"DQN агентот постигнува macro-F1 од {pm(cvR[DQN]['macro_f1'])} и е {rank_dqn_R}. од шесте "
  f"модели. Најдобар е моделот „{bR_name}“ со macro-F1 = {pm(bR['macro_f1'])}. Разликите меѓу DQN, SVM и случајната "
  f"шума се помали од стандардната девијација меѓу преклопувањата, што значи дека агентот кој учи "
  f"само од награди е рамноправен со класичните надгледувани модели. Мнозинската класа постигнува "
  f"само {cvR['Мнозинска класа']['macro_f1'][0]:.2f}, што покажува колку е важно да се следи "
  f"macro-F1 наместо точноста.")
f_lc = FIGURE(FIG / "risk_07_learning_curve.png", "Крива на учење: вкупна награда во епизода и macro-F1 на тест множеството", 14)
P(f"Кривата на учење (Сл. {f_lc}) го покажува типичното однесување на DQN. Во почетокот ε е блиску до 1 "
  f"и агентот главно погодува случајно, па вкупната награда е негативна. Како што ε опаѓа, наградата "
  f"расте и се стабилизира по околу 180-тата епизода, кога ε го достигнува минимумот. Macro-F1 на "
  f"тест множеството уште по десеттата епизода е висок, бидејќи и тогаш мрежата веќе извршила "
  f"неколку илјади ажурирања од меморијата. На финалното тест множество агентот постигнува "
  f"macro-F1 = {R['test']['macro_f1']:.3f} и балансирана точност {R['test']['balanced_accuracy']:.3f}.")
FIGURE(FIG / "risk_08_confusion.png", "Матрица на конфузија на агентот за нивото на ризик (тест множество)", 10)
P("Повеќето грешки се меѓу соседни класи, што е очекувано, бидејќи границите меѓу класите на RI "
  "се остри прагови, а примероците близу до прагот лесно се мешаат. Најсериозната грешка е што "
  "два примерока со многу висок ризик се означени како умерени; таква грешка во пракса може да се "
  "казни посилно со зголемување на тежината во функцијата на награда. Агентот ниту еднаш не ги "
  "меша крајните класи „Низок“ и „Многу висок“.")

H2("5.6 Резултати: препознавање на изворот на загадување")
TABLE("Резултати од 5-кратна крос-валидација за задачата 2 (средина ± стандардна девијација)",
      ["Модел", "Точност", "Балансирана точност", "Macro-F1"], cv_rows(cvS),
      [5.2, 3.4, 3.8, 3.4], size=10, align=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 3)
FIGURE(FIG / "source_06_model_comparison.png", "Споредба на моделите за изворот на загадување (macro-F1)", 14)
P(f"Кај препознавањето на изворот агентот е {rank_dqn_S}. со macro-F1 = {pm(cvS[DQN]['macro_f1'])} "
  f"и има највисока балансирана точност од сите модели ({pm(cvS[DQN]['balanced_accuracy'])}). "
  f"Пондерираната награда е корисна токму тука: депонијата има само {sites['Депонија']} примероци, "
  f"а агентот поради поголемата тежина на наградата не ја занемарува. Логистичката регресија е "
  f"значително послаба ({cvS['Логистичка регресија']['macro_f1'][0]:.2f}), што потврдува дека "
  f"границите меѓу изворите се нелинеарни.")
FIGURE(FIG / "source_08_confusion.png", "Матрица на конфузија на агентот за изворот на загадување (тест множество)", 10)

H2("5.7 Објаснување на агентот за нивото на ризик")
P("Глобалната важност на секој метал е пресметана како средна апсолутна SHAP вредност врз "
  "Q-вредностите на сите четири акции и е прикажана на следната слика.")
FIGURE(FIG / "risk_09_shap_global.png", "Глобална SHAP важност на металите за Q-вредностите на агентот за ризик", 14)
P(f"Агентот најмногу ги користи {topR['DQN агент (Kernel SHAP)'][0]} и "
  f"{topR['DQN агент (Kernel SHAP)'][1]}, што се совпаѓа со доменската анализа од поглавје 4.6: Cd "
  f"и Hg заедно носат {er['Cd'] + er['Hg']:.0f}% од RI. Агентот не ја видел формулата за RI, ниту "
  f"факторите на токсичност; тој ги научил само од наградите.")
f_bs = FIGURE(FIG / "risk_10_shap_beeswarm.png", "SHAP вредности за Q(s, „Многу висок“): секоја точка е еден тест примерок", 13)
P(f"Дијаграмот на Сл. {f_bs} ја покажува и насоката на влијанието: високите концентрации на Cd и Hg "
  "(црвени точки) ја зголемуваат Q-вредноста за „Многу висок ризик“, а ниските (сини) ја намалуваат. "
  "Тоа е монотона и физички смислена врска.")
f_wf = FIGURE(FIG / "risk_11_shap_waterfall.png", f"Локално објаснување за примерокот {wfR['id']} ({wfR['site'].lower()})", 13)
P(f"Сл. {f_wf} објаснува една конкретна одлука. Примерокот {wfR['id']} од {wfR['site'].lower()} има "
  f"RI = {wfR['RI']:.0f}, а агентот правилно избира „{wfR['pred']}“. Најголем позитивен придонес "
  f"има живата ({wfR['values_mgkg']['Hg']} mg/kg, околу "
  f"{wfR['values_mgkg']['Hg'] / M['background_mgkg']['Hg']:.0f} пати над позадината) и арсенот "
  f"({wfR['values_mgkg']['As']:g} mg/kg). Кадмиумот ({wfR['values_mgkg']['Cd']} mg/kg) е низок за "
  f"високоризичен примерок и ја намалува вредноста. Ова е точно расудувањето на експерт: ризикот "
  f"тука го носат Hg и As, а не Cd.")
FIGURE(FIG / "risk_12_permutation.png", "Пермутациска важност на металите за агентот за ризик", 13)
f_ic = FIGURE(FIG / "risk_13_importance_comparison.png", "Споредба на важноста според SHAP, пермутации, случајна шума и доменскиот удел во RI", 14.5)
P(f"За да се провери дали објаснувањата се веродостојни, на Сл. {f_ic} се споредени четири извори на "
  f"важност. Трите најважни метали според пермутациската важност на агентот се "
  f"{', '.join(topR['Пермутациска важност (DQN)'])}, исто како и според уделот во RI "
  f"({', '.join(topR['Удел во RI (домен)'])}). Спирмановата корелација на рангирањата меѓу SHAP за "
  f"агентот и пермутациската важност е {spR['Пермутациска важност (DQN)']:.2f}, а меѓу SHAP и "
  f"доменскиот удел {spR['Удел во RI (домен)']:.2f}. Случајната шума дава поголема важност на Cu и "
  f"Zn (ρ = {spR['Random Forest (Tree SHAP)']:.2f} со агентот), веројатно поради нивната силна "
  f"корелација со Cd: шумата може да го „замени“ Cd со корелираниот Zn, а агентот се потпира на "
  f"вистинскиот токсичен метал.")
FIGURE(FIG / "risk_14_surrogate_tree.png", "Дрво-сурогат кое ја имитира политиката на агентот за ризик", 16)
P(f"Дрвото-сурогат со длабочина {R.get('surrogate_depth', 3)} се согласува со агентот кај "
  f"{R['surrogate_fidelity_test']:.0%} од тест примероците. Правилата, преведени во mg/kg, се "
  f"дадени во Прилог 2. Првата поделба е според Cu (околу 46 mg/kg), со што се издвојуваат "
  f"индустриски загадените примероци, а потоа примероците се делат главно според Hg и Cd, со "
  f"прагови кои одговараат на неколкукратно надминување на позадинските вредности. Верноста не е 100%, што покажува дека "
  f"агентот користи и пофини комбинации од металите; дрвото е добро приближување, но не и замена "
  f"за агентот.")

H2("5.8 Објаснување на агентот за изворот на загадување")
FIGURE(FIG / "source_09_shap_global.png", "Глобална SHAP важност на металите за агентот за извор", 14)
P(f"За препознавање на изворот агентот користи поширок спектар на метали: најважни според SHAP се "
  f"{', '.join(topS['DQN агент (Kernel SHAP)'])}, а според пермутациите "
  f"{', '.join(topS['Пермутациска важност (DQN)'])}. Ова е очекувано, бидејќи изворите се разликуваат "
  f"по односите меѓу повеќе метали, а не по еден метал.")
f_sbs = FIGURE(FIG / "source_10_shap_beeswarm.png", "SHAP вредности за Q(s, „Индустриска зона“)", 13)
P(f"Сл. {f_sbs} покажува кои метали го тераат агентот да избере „индустриска зона“. Високите Cu, Pb, Cr "
  f"и Cd ја зголемуваат оваа Q-вредност, а високиот As ја намалува, што се совпаѓа со табела 4.3 "
  f"(индустриската зона има најнизок арсен). Интересно е што високиот Zn ја //намалува// "
  f"Q-вредноста, иако индустриските почви имаат најмногу Zn. Причината е силната корелација на Zn "
  f"со Cd и Cu (ρ = {rho.loc['Zn', 'Cd']:.2f} и {rho.loc['Zn', 'Cu']:.2f}): агентот го користи "
  "односот меѓу нив, а Kernel SHAP, кој претпоставува независни влезови, тој заеднички ефект го "
  "распределува на поединечни метали. Ова е важно ограничување: кај корелирани влезови SHAP "
  "вредностите треба да се толкуваат во група, а не секоја посебно.")
FIGURE(FIG / "source_11_shap_waterfall.png", f"Локално објаснување за примерокот {wfS['id']} ({wfS['site'].lower()})", 13)
FIGURE(FIG / "source_13_importance_comparison.png", "Споредба на важноста на металите за изворот на загадување", 14.5)
FIGURE(FIG / "source_14_surrogate_tree.png", "Дрво-сурогат кое ја имитира политиката на агентот за извор", 16)
P(f"Дрвото-сурогат за изворот има верност од {S['surrogate_fidelity_test']:.0%} и ги дава "
  f"најчитливите правила (Прилог 2). Првата поделба е според Hg: примероците со повеќе жива се "
  f"главно од паркови, освен ако имаат низок As или висок Cr, што ги насочува кон индустриската "
  f"зона. Кај примероците со малку жива, високиот Zn и Pb ја означуваат индустриската зона, а "
  f"ниските Cu и Zn депонијата. Овие правила се совпаѓаат со групите извори откриени со PCA.")

H2("5.9 Дискусија и ограничувања")
bullet(f"**Мала база.** {M['n_samples']} примероци од еден град се доволни за демонстрација, но не "
       f"и за општ модел. Стандардната девијација меѓу преклопувањата е 4–6 процентни поени.")
bullet("**Ознаките за ризик се изведени од влезовите.** Задачата 1 намерно проверува дали агентот ќе "
       "ја открие логиката на RI; во реална примена ознаките би доаѓале од независна проценка "
       "(на пр. биолошки тестови).")
bullet(f"**Цена на DRL.** Тренирањето на агентот трае околу {dqn_time:.0f} s, "
       f"наспроти под 1 s за базните модели, а точноста е слична. Предноста на DRL не е во "
       f"точноста, туку во флексибилната награда и во можноста за проширување кон вистински "
       f"секвенцијални одлуки, на пр. агент кој одлучува кој метал да се измери следен за да се "
       f"намалат трошоците за анализа.")
bullet("**Ограничувања на XAI.** Kernel SHAP претпоставува независни влезови, а дрвото-сурогат "
       "е само приближување на политиката. Затоа се користат повеќе методи и се проверува дали "
       "се согласуваат меѓу себе и со доменското знаење.")

# ============================================================================ 6. ЗАКЛУЧОК
chapter[0] = 6
H1("6. ЗАКЛУЧОК")
P("Во проектот е реализиран систем за детекција на загадување на почвата кој ги комбинира длабокото "
  "принудно учење и објаснувачката вештачка интелигенција. Врз основа на добиените резултати може "
  "да се заклучи следново:")
numbered([
    f"Анализата на базата откри три групи извори: индустриско-сообраќајна група (Cu, Zn, Cd, Pb), "
    f"геогена група (Ni, Cr) и посебни извори за As и Hg. Еколошкиот ризик го носат Cd и Hg "
    f"({er['Cd'] + er['Hg']:.0f}% од RI), а почвата околу депонијата е најмалку загадена.",
    f"Класификацијата формулирана како MDP со пондерирана награда е функционален пристап: DQN "
    f"агентот постигнува macro-F1 од {cvR[DQN]['macro_f1'][0]:.2f} за нивото на ризик и "
    f"{cvS[DQN]['macro_f1'][0]:.2f} за изворот, рамноправно со надгледуваните модели, а кај "
    f"изворот има највисока балансирана точност.",
    "Теоретски е покажано дека, кога следната состојба не зависи од акцијата, оптималниот агент е "
    "Баесов класификатор чувствителен на трошоци, со тежини еднакви на тежините на наградата.",
    "Објаснувањата на агентот се согласуваат со доменското знаење: без да ја види формулата за RI, "
    "агентот ги издвојува Cd и Hg како клучни метали, а дрвото-сурогат дава правила во mg/kg кои "
    "можат да ги проверат експерти.",
    "Користењето на повеќе XAI методи е неопходно: кај силно корелираните метали (Zn, Cd, Cu) "
    "поединечните SHAP вредности можат да заведат, па објаснувањата треба да се проверуваат меѓусебно.",
])
P("Понатамошната работа може да оди во три насоки: (1) примена на поголеми бази, на пример "
  "европската LUCAS база со илјадници примероци; (2) вистинска секвенцијална задача, во која агентот "
  "одлучува кој метал да се измери следен и кога има доволно информации за одлука, со награда "
  "која ги вклучува трошоците за лабораториска анализа; и (3) примена на SHAP методи кои ја "
  "земаат предвид корелацијата меѓу влезовите.")

# ============================================================================ 7. ЛИТЕРАТУРА
chapter[0] = 7
H1("7. ЛИТЕРАТУРА")
refs = [
    "Sutton, R.S., and Barto, A.G., //Reinforcement Learning: An Introduction//, 2nd ed. MIT Press, Cambridge, Massachusetts, 2018.",
    "Bishop, C.M., //Neural Networks for Pattern Recognition//. Clarendon Press, Oxford, 1995.",
    "Plaat, A., //Deep Reinforcement Learning//. Springer Nature, Singapore, 2022. https://doi.org/10.1007/978-981-19-0638-1",
    "Вељановска, К., //Теоретски основи на принудно учење// (скрипта). ФИКТ, Универзитет „Св. Климент Охридски“, Битола.",
    "Mnih, V., Kavukcuoglu, K., Silver, D., et al., Human-level control through deep reinforcement learning, //Nature//, 2015, Vol. 518, No. 7540, pp. 529–533.",
    "Mnih, V., Kavukcuoglu, K., Silver, D., et al., Playing Atari with Deep Reinforcement Learning, arXiv:1312.5602, 2013.",
    "Van Hasselt, H., Guez, A., and Silver, D.: “Deep Reinforcement Learning with Double Q-Learning”, Proceedings of the AAAI Conference on Artificial Intelligence, Vol. 30, No. 1, 2016.",
    "Watkins, C.J.C.H., and Dayan, P., Q-learning, //Machine Learning//, 1992, Vol. 8, pp. 279–292.",
    "Lin, E., Chen, Q., and Qi, X., Deep reinforcement learning for imbalanced classification, //Applied Intelligence//, 2020, Vol. 50, No. 8, pp. 2488–2502.",
    "Lundberg, S.M., and Lee, S.-I.: “A Unified Approach to Interpreting Model Predictions”, Advances in Neural Information Processing Systems 30 (NeurIPS), 2017.",
    "Ribeiro, M.T., Singh, S., and Guestrin, C.: “Why Should I Trust You?: Explaining the Predictions of Any Classifier”, Proceedings of the 22nd ACM SIGKDD Conference, San Francisco, 2016, pp. 1135–1144.",
    "Breiman, L., Random Forests, //Machine Learning//, 2001, Vol. 45, pp. 5–32.",
    "Puiutta, E., and Veith, E.M.S.P.: “Explainable Reinforcement Learning: A Survey”, Machine Learning and Knowledge Extraction (CD-MAKE 2020), Lecture Notes in Computer Science, Vol. 12279, Springer, 2020, pp. 77–95.",
    "Heuillet, A., Couthouis, F., and Díaz-Rodríguez, N., Explainability in deep reinforcement learning, //Knowledge-Based Systems//, 2021, Vol. 214, 106685.",
    "Håkanson, L., An ecological risk index for aquatic pollution control: a sedimentological approach, //Water Research//, 1980, Vol. 14, No. 8, pp. 975–1001.",
    "Müller, G., Index of geoaccumulation in sediments of the Rhine River, //GeoJournal//, 1969, Vol. 2, No. 3, pp. 108–118.",
    "Zhou, H., Ouyang, T., Guo, Y., Peng, S., He, C., and Zhu, Z., Assessment of Soil Heavy Metal Pollution and Its Ecological Risk for City Parks, Vicinity of a Landfill, and an Industrial Area within Guangzhou, South China, //Applied Sciences//, 2022, Vol. 12, No. 18, 9345.",
    "Zhou, H. et al., Data for Assessment of soil heavy metal pollution and its ecological risk, Mendeley Data, V1, 2022. https://doi.org/10.17632/zrz3g2s8rm.1",
    "Zhao, Y., Wei, Z., and Wen, J., Prediction of Soil Heavy Metal Content Based on Deep Reinforcement Learning, //Scientific Programming//, 2022, Article 1476565.",
    "Xu, Z.Q., Ni, S.J., Tuo, X.G., and Zhang, C.J., Calculation of heavy metals’ toxicity coefficient in the evaluation of potential ecological risk index, //Environmental Science & Technology// (China), 2008, Vol. 31, No. 2, pp. 112–115.",
    "Lundberg, S.M., Erion, G., Chen, H., et al., From local explanations to global understanding with explainable AI for trees, //Nature Machine Intelligence//, 2020, Vol. 2, No. 1, pp. 56–67.",
    "Bastani, O., Pu, Y., and Solar-Lezama, A.: “Verifiable Reinforcement Learning via Policy Extraction”, Advances in Neural Information Processing Systems 31 (NeurIPS), 2018.",
    "China National Environmental Monitoring Centre (CNEMC), //The Background Values of Chinese Soil Elements//. China Environmental Science Press, Beijing, 1990.",
    "Lin, L.-J., Self-improving reactive agents based on reinforcement learning, planning and teaching, //Machine Learning//, 1992, Vol. 8, pp. 293–321.",
    "Pedregosa, F., et al., Scikit-learn: Machine Learning in Python, //Journal of Machine Learning Research//, 2011, Vol. 12, pp. 2825–2830.",
]
for i, ref in enumerate(refs, 1):
    p = doc.add_paragraph(style="TextMK")
    p.paragraph_format.left_indent = Cm(0.9)
    p.paragraph_format.first_line_indent = Cm(-0.9)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.tab_stops.add_tab_stop(Cm(0.9))
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_rich(p, f"[{i}]\t{ref}", size=11)

# ============================================================================ ПРИЛОЗИ
chapter[0] = 8
H1("ПРИЛОЗИ", center=True)
H2("Прилог 1: Структура на изворниот код и упатство за стартување")
code_block("""masinsko-ucenje/
├── data/guangzhou_heavy_metals.xlsx   оригинална база (Mendeley Data)
├── src/
│   ├── data.py       вчитување, DL/2, позадински вредности, PI, Igeo, NIPI, Er, RI
│   ├── rl_env.py     околина: класификација како MDP со пондерирана награда
│   ├── dqn.py        MLP, Adam, ReplayBuffer, Double DQN агент (NumPy)
│   ├── xai.py        Kernel SHAP, пермутациска важност, дрво-сурогат
│   ├── diagrams.py   шематски дијаграми
│   └── run_all.py    цел експеримент: обрасци → CV → финален агент → XAI
├── results/
│   ├── figures/      сите слики од документацијата
│   ├── tables/       CSV табели и правила на дрвата-сурогати
│   └── metrics.json  сите метрики
├── requirements.txt
└── README.md

python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python src/run_all.py""")
H2("Прилог 2: Правила на дрвата-сурогати (прагови во mg/kg)")
P("**Задача 1: ниво на еколошки ризик**", indent=False)
code_block((TAB / "risk_surrogate_rules.txt").read_text(encoding="utf-8"))
P("", indent=False)
P("**Задача 2: извор на загадување**", indent=False)
code_block((TAB / "source_surrogate_rules.txt").read_text(encoding="utf-8"))
H2("Прилог 3: Клучни делови од изворниот код")
P("Чекор на околината (rl_env.py):", indent=False)
src_env = (PROJ / "src" / "rl_env.py").read_text(encoding="utf-8")
code_block(src_env[src_env.index("    def step"):])
P("Ажурирање на Q-мрежата со Double DQN целта (dqn.py):", indent=False)
src_dqn = (PROJ / "src" / "dqn.py").read_text(encoding="utf-8")
code_block(src_dqn[src_dqn.index("    def _learn"):src_dqn.index("    def train")])


# ============================================================================ списоци на слики и табели
def list_table(items, anchor, label):
    t = make_table([label, "Наслов", "Страна"], [[n, c, ""] for n, c, _ in items], [2.6, 11.6, 1.8], size=10,
                   align=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER])
    for i, (_, _, bm) in enumerate(items, 1):
        p = t.cell(i, 2).paragraphs[0]
        field(p, f" PAGEREF {bm} \\h ", str(PAGES.get(bm, "00")), size=10)
    anchor._p.addnext(t._tbl)


list_table(figures, fig_anchor, "Слика број")


def fld_char(p, kind):
    r = p.add_run()
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), kind)
    r._r.append(e)


def build_toc():
    """TOC поле чија зачувана содржина се вистинските наслови со броеви на страници."""
    paras = []
    for i, (level, text) in enumerate(toc_entries):
        p = doc.add_paragraph(style="TextMK")
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.left_indent = Cm(0 if level == 1 else 0.8)
        pf.space_after = Pt(2 if level == 2 else 4)
        pf.space_before = Pt(6 if level == 1 else 0)
        pf.line_spacing = 1.15
        pf.tab_stops.add_tab_stop(Cm(TEXT_W), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if i == 0:
            fld_char(p, "begin")
            r = p.add_run()
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = ' TOC \\o "1-2" \\h \\z \\u '
            r._r.append(it)
            fld_char(p, "separate")
        add_rich(p, f"{text}\t{PAGES.get('H:' + text, '00')}", size=12 if level == 1 else 11.5,
                 base_bold=(level == 1))
        paras.append(p)
    fld_char(paras[-1], "end")
    for p in reversed(paras):
        toc_anchor._p.addnext(p._p)


build_toc()
Path(OUT.with_suffix(".entries.json")).write_text(json.dumps(
    {"headings": [t for _, t in toc_entries], "captions": [[n, bm] for n, _, bm in figures + tables]},
    ensure_ascii=False))
list_table(tables, tab_anchor, "Табела број")

# Word да ги ажурира полињата (содржина, броеви на страни) при отворање
settings = doc.settings.element
upd = OxmlElement("w:updateFields")
upd.set(qn("w:val"), "true")
settings.append(upd)

doc.save(OUT)
print("saved", OUT, "figures:", len(figures), "tables:", len(tables))
