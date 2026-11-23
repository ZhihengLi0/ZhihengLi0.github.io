#!/usr/bin/env python3
"""Build the CV as .docx (python-docx).  The PDF is made with LibreOffice:

    python3 cv/build_cv.py                 # -> cv/CV_ZhihengLi_<date>.docx (no phone number, for the website)
    python3 cv/build_cv.py --phone --out ~/cv_private/CV_ZhihengLi_<date>_full.docx
    module load libreoffice/12.05.22 && (cd ~ && libreoffice --headless --convert-to pdf --outdir <dir> <docx>)

Layout: page 1 is read in ten seconds (education, then one line per result, by project);
page 2 says how the work was done, by method, so that nothing is said twice.

Inline markup in the strings below: **bold**, *italic*.  A trailing "\t<date>" is right-aligned.
"""
import argparse, datetime, re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches

FONT = "Times New Roman"
BODY = 11
PAGE_W, MARGIN_LR, MARGIN_TB = 8.5, 0.7, 0.6
RIGHT_TAB = Inches(PAGE_W - 2 * MARGIN_LR)


def add_runs(p, text, size=BODY):
    """**bold** and *italic* markup -> runs; '\t' stays a tab."""
    for tok in re.split(r"(\*\*.+?\*\*|\*.+?\*)", text):
        if not tok:
            continue
        bold = tok.startswith("**")
        ital = not bold and tok.startswith("*")
        r = p.add_run(tok.strip("*"))
        r.bold, r.italic = bold, ital
        r.font.name, r.font.size = FONT, Pt(size)
        r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return p


def para(doc, text="", size=BODY, align=None, before=0, after=0, left=0, hanging=0, right_tab=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(before), Pt(after), 1.0
    if align:
        p.alignment = align
    if left or hanging:
        pf.left_indent = Inches(left)
        pf.first_line_indent = Inches(-hanging) if hanging else None
    if right_tab:
        pf.tab_stops.add_tab_stop(RIGHT_TAB, WD_TAB_ALIGNMENT.RIGHT)
    add_runs(p, text, size)
    return p


def rule(p):
    pPr = p._element.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "8"), ("w:space", "1"), ("w:color", "000000")):
        b.set(qn(k), v)
    bdr.append(b)
    pPr.append(bdr)


def section(doc, title, new_page=False):
    p = para(doc, f"**{title}**", size=BODY, before=0 if new_page else 10, after=4)
    p.paragraph_format.page_break_before = new_page
    rule(p)


def bullet(doc, text):
    """Hanging-indent bullet; a trailing '\t<date>' lands on the right margin."""
    return para(doc, "•\t" + text, left=0.25, hanging=0.17, after=3).paragraph_format


def entry(doc, left, right, bold=True, italic=False):
    t = f"**{left}**" if bold else (f"*{left}*" if italic else left)
    r = f"*{right}*" if italic and not bold else right
    para(doc, f"{t}\t{r}", before=6)


def build(phone):
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Inches(PAGE_W), Inches(11)
    s.left_margin = s.right_margin = Inches(MARGIN_LR)
    s.top_margin = s.bottom_margin = Inches(MARGIN_TB)
    st = doc.styles["Normal"]
    st.font.name, st.font.size = FONT, Pt(BODY)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    # bullet paragraphs: tab stop for the bullet glyph at the hanging position
    doc.styles["Normal"].paragraph_format.tab_stops.add_tab_stop(Inches(0.25))

    para(doc, "**Zhiheng (Kevin) Li**", size=18, align=WD_ALIGN_PARAGRAPH.CENTER, right_tab=False)
    contact = "li004628@umn.edu | " + ("+1 (612) 283-4843 | " if phone else "") + \
        "Minneapolis, MN | github.com/ZhihengLi0 | zhihengli0.github.io"
    para(doc, contact, size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=2, right_tab=False)

    # ================================================================ page 1
    # ---------------------------------------------------------------- education
    section(doc, "EDUCATION")
    entry(doc, "University of Minnesota, Twin Cities", "Expected May 2028")
    para(doc, "*B.S. in Mathematics, minor in Computer Science*", after=3)
    bullet(doc, "**GPA 4.0/4.0** | Dean's List, Fall 2025 and Spring 2026 | UROP Fellowship, Summer 2026")
    bullet(doc, "**Selected coursework:** Applied Linear Algebra†, Sequences, Series, and Foundations "
                "(proof-based)†, Cryptology and Number Theory (5000-level)†, Algorithms and Data Structures†, "
                "Probability and Statistics†, Linear Algebra and Differential Equations, Multivariable Calculus "
                "(† in progress)")
    bullet(doc, "**Registered for Spring 2027 (5000-level):** Machine Learning Fundamentals, Basic Theory of "
                "Probability and Statistics, Ordinary Differential Equations, Analysis of Numerical Algorithms")

    # ---------------------------------------------------------------- research, one line per result
    section(doc, "RESEARCH EXPERIENCE")
    entry(doc, "SuperCDMS Dark Matter Experiment, University of Minnesota", "Oct 2025 – Present")
    para(doc, "*Undergraduate Research Assistant; advisor: Prof. Yan Liu*")
    para(doc, "An international experiment that looks for dark matter with sensors cooled close to absolute zero.",
         after=3)
    bullet(doc, "**Signal shapes:** extracted the reference signal shapes of 13 detectors from about 120 GB of raw "
                "recordings (curve fitting, PCA) and delivered them to the analysis team.")
    bullet(doc, "**Sensor model:** measured how much of a particle's energy the sensors collect, and built a "
                "differential-equation model of the sensor, fitted to calibration data, to refine it.")
    bullet(doc, "**Energy estimate:** combined 12 sensor channels into one energy by least squares, about four "
                "times sharper than the plain sum at the calibration energy.")
    bullet(doc, "**Data search:** built and maintain a chat bot that finds data from plain-language questions "
                "(text classifier) in the collaboration's Slack workspace; kept it in service through the "
                "collaboration's database upgrade.")
    bullet(doc, "**Lab work:** measured the readout electronics on a bench to separate their effect from the "
                "sensor's, and built the alert system for the lab's refrigerator.")
    bullet(doc, "**Talks:** presented this work 3 times at collaboration meetings, to about 30 people each.")

    entry(doc, "Mouse Eye Tracking, with Kaiwen Sheng (Ph.D. student, Stanford University)", "Aug 2026 – Present")
    para(doc, "*Research Collaborator (remote)*", after=3)
    bullet(doc, "**Eye tracking:** trained a deep-learning tracker (DeepLabCut) on about 800 hand-labeled frames "
                "to follow the pupil and eyelids in infrared videos of mice.")
    bullet(doc, "**Finding errors:** designed a way to find wrong frames without labels, and confirmed it with a "
                "blind human check.")

    # ================================================================ page 2
    # ---------------------------------------------------------------- how the work was done, by method
    section(doc, "METHODS AND SKILLS, AS USED IN RESEARCH", new_page=True)
    bullet(doc, "**Differential-equation modeling:** two coupled equations (electrical and thermal) describe the "
                "sensor; I linearized them, fitted four parameters to the measured frequency response, and checked "
                "the code against published results.")
    bullet(doc, "**Least squares and PCA:** PCA over thousands of aligned signals gives each detector's typical "
                "shapes; the weights that combine the channels into one energy were learned on half of the events "
                "and tested on the other half, over 20 random splits.")
    bullet(doc, "**Machine learning for text and signals:** TF-IDF features with logistic regression route "
                "questions in the search bot (about 11,000 settings per data set); a random forest flags bad "
                "signals in calibration data, checked by 5-fold cross-validation.")
    bullet(doc, "**Deep learning for images:** a self-training loop retrains the eye tracker to repair the frames "
                "it gets wrong; I measured the gain on hand-labeled frames and with a blind human check.")
    bullet(doc, "**Computing at scale:** Python (NumPy, SciPy, scikit-learn) with batch jobs on the university "
                "cluster; processed about 120 GB of recordings and cached the fits so that results rebuild in "
                "seconds.")
    bullet(doc, "**Software others rely on:** the search bot is tested by replaying logged requests before each "
                "release; the refrigerator alerts copy a database every minute and post to Slack.")
    bullet(doc, "**Measurement:** ran bench tests of the readout board with its feedback loop open and closed, "
                "and fitted a simple model of the loop.")

    # ---------------------------------------------------------------- industry
    section(doc, "OTHER EXPERIENCE")
    entry(doc, "Low-Carbon Transition and Industrial Monitoring Platform", "Oct 2024 – May 2025; Aug – Sep 2026")
    para(doc, "*Faculty-led researcher (research phase), then Algorithm Engineer (industry phase) at Shanghai "
              "Huaruizhongxin Technology Co., Ltd.; Beijing and Shanghai, China*", after=3)
    bullet(doc, "**Data cleaning:** designed and implemented rules that detect and repair range, constant, trend, "
                "missing-data and communication errors in industrial time-series data, for an energy and "
                "carbon-emissions monitoring platform.")
    bullet(doc, "**Research phase:** collected data and built the database for a faculty-led study of the "
                "low-carbon transition of China's steel industry.")

    # ---------------------------------------------------------------- additional
    section(doc, "ADDITIONAL INFORMATION")
    bullet(doc, "**Award:** 1st Prize, Beijing University Student Innovation & Entrepreneurship Competition "
                "(Science & Technology Track).")
    bullet(doc, "**Team project:** led a student team that designed a billiards rest, from CAD model to "
                "3D-printed prototypes tested with players.")
    bullet(doc, "**Languages:** Mandarin Chinese (native), English (fluent).")
    return doc


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--phone", action="store_true", help="include the phone number")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    out = a.out or f"cv/CV_ZhihengLi_{datetime.date.today():%Y%m%d}.docx"
    build(a.phone).save(out)
    print(out)
