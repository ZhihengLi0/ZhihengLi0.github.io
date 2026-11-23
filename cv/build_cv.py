#!/usr/bin/env python3
"""Build the CV as .docx (python-docx).  The PDF is made with LibreOffice:

    python3 cv/build_cv.py                 # -> cv/CV_ZhihengLi_<date>.docx (no phone number, for the website)
    python3 cv/build_cv.py --phone --out ~/cv_private/CV_ZhihengLi_<date>_full.docx
    module load libreoffice/12.05.22 && (cd ~ && libreoffice --headless --convert-to pdf --outdir <dir> <docx>)

Layout: page 1 is a complete CV read in ten seconds (education, one line per research result,
skills as used, other experience, honors); page 2 gives the research details, project by project
(why, how, result), so that page 1 states results and page 2 states methods.

Inline markup in the strings below: **bold**, *italic*.  A trailing "\t<date>" is right-aligned.
"""
import argparse, datetime, re
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Inches

FONT = "Times New Roman"
BODY = 10.5
PAGE_W, MARGIN_LR, MARGIN_TB = 8.5, 0.65, 0.5
RIGHT_TAB = Inches(PAGE_W - 2 * MARGIN_LR)
BULLET_AFTER = 2      # pt after each bullet
SECTION_BEFORE = 7    # pt before each section heading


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
    p = para(doc, f"**{title}**", size=BODY + 0.5, before=0 if new_page else SECTION_BEFORE, after=3)
    p.paragraph_format.page_break_before = new_page
    rule(p)


def bullet(doc, text):
    """Hanging-indent bullet; a trailing '\t<date>' lands on the right margin."""
    return para(doc, "•\t" + text, left=0.25, hanging=0.17, after=BULLET_AFTER).paragraph_format


def entry(doc, left, right, bold=True, italic=False, before=5):
    t = f"**{left}**" if bold else (f"*{left}*" if italic else left)
    r = f"*{right}*" if italic and not bold else right
    para(doc, f"{t}\t{r}", before=before, after=1)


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

    para(doc, "**Zhiheng (Kevin) Li**", size=17, align=WD_ALIGN_PARAGRAPH.CENTER, right_tab=False)
    contact = "li004628@umn.edu | " + ("+1 (612) 283-4843 | " if phone else "") + \
        "Minneapolis, MN | github.com/ZhihengLi0 | zhihengli0.github.io"
    para(doc, contact, size=10, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, right_tab=False)

    # ================================================================ page 1: the complete CV
    # ---------------------------------------------------------------- education
    section(doc, "EDUCATION")
    entry(doc, "University of Minnesota, Twin Cities", "Expected May 2028", before=0)
    para(doc, "*B.S. in Mathematics, minor in Computer Science*", after=2)
    bullet(doc, "**GPA 4.0/4.0** | Dean's List, Fall 2025 and Spring 2026")
    bullet(doc, "**Selected coursework:** Applied Linear Algebra†, Sequences, Series, and Foundations "
                "(proof-based)†, Cryptology and Number Theory (5000-level)†, Algorithms and Data Structures†, "
                "Probability and Statistics†, Linear Algebra and Differential Equations, Multivariable Calculus "
                "(† in progress)")
    bullet(doc, "**Registered for Spring 2027 (5000-level):** Machine Learning Fundamentals, Basic Theory of "
                "Probability and Statistics, Ordinary Differential Equations, Analysis of Numerical Algorithms")
    bullet(doc, "**Directed Reading Program (Fall 2026):** measure and integration theory, as foundations for "
                "optimal transport")

    # ---------------------------------------------------------------- research, one line per result
    section(doc, "RESEARCH EXPERIENCE")
    entry(doc, "SuperCDMS Dark Matter Experiment, University of Minnesota", "Oct 2025 – Present", before=0)
    para(doc, "*Undergraduate Research Assistant; advisor: Prof. Yan Liu*")
    para(doc, "An international experiment that looks for dark matter with sensors cooled close to absolute zero.",
         after=2)
    bullet(doc, "Built the reference signal shapes for 13 detectors (curve fitting, PCA); delivered to the "
                "analysis team.")
    bullet(doc, "Measured how much of a particle's energy the sensors collect; refining it with a "
                "differential-equation model.")
    bullet(doc, "Combined 12 channels by least squares for about four times better energy resolution than "
                "their plain sum.")
    bullet(doc, "Built a chat bot that finds data from plain-language questions; it runs in the collaboration's "
                "Slack workspace.")
    bullet(doc, "Bench-tested the readout electronics alone, to separate their effect from the sensor's.")
    bullet(doc, "Built the lab refrigerator's alert system and extended its thermometer calibration to "
                "5 mK–300 K.")
    bullet(doc, "Gave **3 talks** at collaboration meetings, to about 30 people each.")

    entry(doc, "Mouse Eye Tracking, with Kaiwen Sheng (Ph.D. student, Stanford University)", "Aug 2026 – Present")
    para(doc, "*Research Collaborator (remote)*", after=2)
    bullet(doc, "Measured pupil size and eye opening in 1.3 million video frames with a deep-learning tracker "
                "trained on about 800 hand-labeled frames.")
    bullet(doc, "Added a self-correction step that finds and repairs wrong frames with no new labels.")

    # ---------------------------------------------------------------- skills, as used
    section(doc, "TECHNICAL SKILLS, AS USED")
    bullet(doc, "**Mathematical modeling:** a differential-equation model of a sensor, fitted to measured data by "
                "least squares (SciPy).")
    bullet(doc, "**Machine learning:** PCA, regression and classifiers (scikit-learn); deep-learning pose "
                "estimation (DeepLabCut).")
    bullet(doc, "**Scientific computing:** Python (NumPy, SciPy, pandas) and cluster batch jobs, on 120 GB of "
                "signals and 1.3 million video frames.")
    bullet(doc, "**Software:** Git, Linux, PostgreSQL, REST and Slack APIs, in tools used by collaborators.")
    bullet(doc, "**Languages:** Mandarin Chinese (native), English (fluent).")

    # ---------------------------------------------------------------- other experience
    section(doc, "OTHER EXPERIENCE")
    entry(doc, "Low-Carbon Transition and Industrial Monitoring Platform", "Oct 2024 – May 2025; Aug – Sep 2026",
          before=0)
    para(doc, "*Faculty-led researcher, then Algorithm Engineer at Shanghai Huaruizhongxin Technology Co., Ltd.*",
         after=2)
    bullet(doc, "Designed and implemented data-cleaning rules for industrial time-series data (range, constant, "
                "trend, missing-data and communication errors), validated on multi-day data and delivered to the "
                "platform.")
    bullet(doc, "Earlier, built the database for a faculty-led study of the low-carbon transition of China's "
                "steel industry.")
    entry(doc, "Student Entrepreneurship Project, Team Leader", "Oct 2024 – Jun 2025")
    bullet(doc, "Led a team that designed a billiards rest, from CAD model to 3D-printed prototypes tested with "
                "players; invited to present at the Tsinghua X-Lab & Kering Entrepreneurship Roadshow.")

    # ---------------------------------------------------------------- honors
    section(doc, "HONORS AND AWARDS")
    bullet(doc, "**UROP Fellowship**, University of Minnesota (Summer 2026); Tau Sigma Honor Society")
    bullet(doc, "**1st Prize**, Beijing University Student Innovation & Entrepreneurship Competition "
                "(Science & Technology Track)")
    bullet(doc, "**2nd Prize**, NECCS National English Competition for College Students")

    # ================================================================ page 2: research details, by project
    section(doc, "RESEARCH DETAILS, BY PROJECT", new_page=True)

    entry(doc, "SuperCDMS: signal shapes for 13 detectors", "May – Jul 2026", before=0)
    bullet(doc, "Each signal is measured by fitting a reference shape to it; I built these shapes for 13 "
                "detectors with 12 channels each.")
    bullet(doc, "Selected clean events at a known energy from about 120 GB of raw recordings, fitted each with two "
                "exponentials, and built per-channel shapes and cross-channel PCA shapes; delivered before the "
                "June 2026 reprocessing.")

    entry(doc, "SuperCDMS: energy collection and sensor model", "Jul 2026 – Present", before=8)
    bullet(doc, "Converted each signal from current to absorbed power with the sensor's equations and integrated "
                "it, giving the fraction of a particle's energy that the sensors collect; checked against the "
                "collaboration's own estimate.")
    bullet(doc, "That step treats the sensor as instantaneous. To remove the approximation, derived the sensor's "
                "two coupled differential equations (electrical and thermal) and linearized them around the "
                "operating point.")
    bullet(doc, "Fitted the model's four parameters to the measured frequency response with an independent "
                "implementation written from the equations; it reproduces the response in the standard reference "
                "(Irwin and Hilton, 2005).")

    entry(doc, "SuperCDMS: readout electronics bench test", "Nov 2026", before=8)
    bullet(doc, "The sensor is always measured through its readout electronics; measuring the electronics alone "
                "shows what they add to the measured response.")
    bullet(doc, "Sent test signals into the readout board alone, with its feedback loop open and closed: the 12 "
                "channels respond identically with the loop open, and a one-pole model describes the closed loop.")

    entry(doc, "SuperCDMS: energy estimate", "Oct 2026", before=8)
    bullet(doc, "Compared ways to turn 12 channels into one energy on events at a known energy; least-squares "
                "weights give about four times better resolution than the plain sum, on held-out halves over 20 "
                "random splits.")

    entry(doc, "SuperCDMS: data search bot", "Jul 2026 – Present", before=8)
    bullet(doc, "Finding data used to require knowing the database's field names. The bot turns a plain-language "
                "question into conditions on any of about 11,000 recorded settings and returns the matching data "
                "sets.")
    bullet(doc, "A text classifier (TF-IDF + logistic regression) learns from every confirmed question; it runs in "
                "Slack and on the command line, and each release is checked by replaying logged requests.")
    bullet(doc, "It prompted the collaboration to move filtering onto its database server, an upgrade I proposed "
                "and followed up.")

    entry(doc, "SuperCDMS: lab instrumentation", "Oct 2025 – Present", before=8)
    bullet(doc, "**Refrigerator alerts:** copies the refrigerator's control database to a Raspberry Pi every "
                "minute, posts threshold alerts to Slack and plots any sensor on request; later extended to a "
                "liquid-nitrogen scale.")
    bullet(doc, "**Thermometer calibration:** extended two sensors' curves from 7 mK–102 K to 5 mK–300 K, by "
                "interpolation plus a physical model for the extrapolation.")
    bullet(doc, "**LED test data:** pipeline for 11 sensor channels (5,200 events, 10 GB): baseline "
                "removal, glitch detection, alignment and exponential fits; a random forest flags glitches "
                "(5-fold cross-validation).")

    entry(doc, "Mouse eye tracking", "Aug 2026 – Present", before=8)
    para(doc, "Goal: measure the eye in every frame of infrared videos, so that eye behavior can be aligned with "
              "brain recordings, with as little hand labeling as possible.", after=2)
    bullet(doc, "**Labeling:** one fixed procedure for every video (fixed test set, 20 labels per step, stop when "
                "two steps improve by under 3 %); 16 of 19 videos stop improving with at most 40 new labels.")
    bullet(doc, "**Measurements:** pupil area and eye opening for every frame with no smoothing over time, so the "
                "series can be aligned with brain recordings; each mouse's eye-opening threshold was set on 327 "
                "frames judged by eye.")
    bullet(doc, "**Finding errors:** unreliable frames are found without labels (deviation from a time-series fit, "
                "and PCA of the eight tracked points) and repaired from the network's own output; 149 of 174 "
                "repairs were judged correct by eye.")
    bullet(doc, "**Self-training:** retraining on its own repaired and unflagged frames (17 videos so far) cut "
                "wrong test frames from 23 to 8 of 1,190; a second round gave no further gain.")
    return doc


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--phone", action="store_true", help="include the phone number")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    out = a.out or f"cv/CV_ZhihengLi_{datetime.date.today():%Y%m%d}.docx"
    build(a.phone).save(out)
    print(out)
