from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin   = Inches(1.25)
    section.right_margin  = Inches(1.25)

# ── Helper: add a paragraph with chosen style ─────────────────────────────────
def para(text="", style="Normal", bold=False, italic=False, size=12,
         align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=6):
    p = doc.add_paragraph(style=style)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    p.paragraph_format.alignment    = align
    if text:
        run = p.add_run(text)
        run.bold   = bold
        run.italic = italic
        run.font.size = Pt(size)
    return p

def heading(text, level=1, size=14, space_before=12):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    return p

def mixed_para(parts, space_before=0, space_after=6,
               align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    """parts = list of (text, bold, italic, size)"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after  = Pt(space_after)
    p.paragraph_format.alignment    = align
    for text, bold, italic, size in parts:
        run = p.add_run(text)
        run.bold   = bold
        run.italic = italic
        run.font.size = Pt(size)
    return p

# ══════════════════════════════════════════════════════════════════════════════
# TITLE BLOCK
# ══════════════════════════════════════════════════════════════════════════════
title_p = doc.add_paragraph()
title_p.paragraph_format.space_before = Pt(0)
title_p.paragraph_format.space_after  = Pt(4)
title_p.paragraph_format.alignment    = WD_ALIGN_PARAGRAPH.CENTER
r = title_p.add_run("Commercial Law – Assessment 2")
r.bold = True
r.font.size = Pt(16)

sub_p = doc.add_paragraph()
sub_p.paragraph_format.alignment   = WD_ALIGN_PARAGRAPH.CENTER
sub_p.paragraph_format.space_after = Pt(16)
r2 = sub_p.add_run("Contractual Analysis: Jamie and Nathan")
r2.font.size = Pt(13)
r2.italic = True

# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 1
# ══════════════════════════════════════════════════════════════════════════════
heading("Question 1: Whether a Legally Binding Contract Was Formed Between "
        "Jamie and Nathan", level=1, size=14, space_before=10)

# ── Issue ─────────────────────────────────────────────────────────────────────
heading("Issue", level=2, size=12, space_before=8)
mixed_para([
    ("The central question is whether a legally binding contract of employment was "
     "formed between Jamie and Nathan. Specifically, the analysis must determine "
     "which communications constituted an ", False, False, 12),
    ("invitation to treat", False, True, 12),
    (", a mere ", False, False, 12),
    ("provision of information", False, True, 12),
    (", a valid ", False, False, 12),
    ("offer", False, True, 12),
    (", a ", False, False, 12),
    ("counter-offer", False, True, 12),
    (", or a legally effective ", False, False, 12),
    ("acceptance", False, True, 12),
    (". In particular, whether Jamie's silence following Nathan's formal offer—"
     "and her subsequent belated reply—could constitute valid acceptance.", False, False, 12),
], space_before=0, space_after=8)

# ── Rule ──────────────────────────────────────────────────────────────────────
heading("Rule", level=2, size=12, space_before=6)

rule_paras = [
    [("An ", False, False, 12),
     ("invitation to treat (ITT)", True, False, 12),
     (" is not an offer but an invitation for others to make offers. "
      "Advertisements are classically ITTs: ", False, False, 12),
     ("Pharmaceutical Society of Great Britain v Boots Cash Chemists [1952]", False, True, 12),
     ("; ", False, False, 12),
     ("Fisher v Bell [1961]", False, True, 12),
     (".", False, False, 12)],

    [("A ", False, False, 12),
     ("provision of information", True, False, 12),
     (" merely conveys facts in response to an enquiry, without intent to be "
      "immediately bound: ", False, False, 12),
     ("Harvey v Facey [1893]", False, True, 12),
     (".", False, False, 12)],

    [("An ", False, False, 12),
     ("offer", True, False, 12),
     (" is a definite, unequivocal expression of willingness to be bound on "
      "acceptance (", False, False, 12),
     ("Preston Corporation v Edward Leong [1982]", False, True, 12),
     ("). It lapses on expiry of any stipulated time-limit: ", False, False, 12),
     ("Ramsgate Victoria Hotel v Montefiore (1866)", False, True, 12),
     (".", False, False, 12)],

    [("A ", False, False, 12),
     ("counter-offer", True, False, 12),
     (" destroys the original offer and makes the offeree the new offeror: ", False, False, 12),
     ("Hyde v Wrench (1840)", False, True, 12),
     (".", False, False, 12)],

    [("Acceptance", True, False, 12),
     (" must be positive and communicated to the offeror. Crucially, ", False, False, 12),
     ("silence cannot constitute acceptance", True, False, 12),
     (". In ", False, False, 12),
     ("Felthouse v Bindley (1862)", False, True, 12),
     (", the court held that an offeror cannot deem silence as acceptance; "
      "inaction does not bind the offeree.", False, False, 12)],
]

for parts in rule_paras:
    mixed_para(parts, space_before=0, space_after=6, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ── Application ───────────────────────────────────────────────────────────────
heading("Application", level=2, size=12, space_before=6)

app_blocks = [
    [("First", True, False, 12),
     (", Nathan's social-media post advertising a Junior Designer role with a "
      "starting salary \"from $3,000\" is an ", False, False, 12),
     ("invitation to treat", False, True, 12),
     (". Directed at the public at large with non-final pricing, it mirrors the "
      "shelf-display in ", False, False, 12),
     ("Boots Cash Chemists", False, True, 12),
     (" and the window display in ", False, False, 12),
     ("Fisher v Bell", False, True, 12),
     ("—neither binding as an offer.", False, False, 12)],

    [("Second", True, False, 12),
     (", Nathan's email outlining job duties in response to Jamie's enquiry was "
      "a ", False, False, 12),
     ("provision of information", False, True, 12),
     (" only, analogous to the price telegram in ", False, False, 12),
     ("Harvey v Facey", False, True, 12),
     (", and created no contractual obligation.", False, False, 12)],

    [("Third", True, False, 12),
     (", Jamie's reply requesting $3,500 and flexible hours was a ", False, False, 12),
     ("counter-offer", False, True, 12),
     (", which under ", False, False, 12),
     ("Hyde v Wrench", False, True, 12),
     (" destroyed any prior terms. Nathan's silence signified non-acceptance.", False, False, 12)],

    [("Fourth", True, False, 12),
     (", after the interview Nathan issued a written offer at $3,000 per month, "
      "requiring acceptance by the following day—a clear, definite offer under ", False, False, 12),
     ("Preston Corporation v Edward Leong", False, True, 12),
     (".", False, False, 12)],

    [("Fifth", True, False, 12),
     (", Jamie did not respond before the deadline, believing that her conduct "
      "during the interview already demonstrated acceptance. This is untenable. "
      "Under the objective test, Jamie's unexpressed belief is irrelevant; her "
      "silence did not communicate acceptance to Nathan. Per ", False, False, 12),
     ("Felthouse v Bindley (1862)", False, True, 12),
     (", silence cannot constitute acceptance.", False, False, 12)],

    [("Sixth", True, False, 12),
     (", Jamie's belated message was ineffective. Under ", False, False, 12),
     ("Ramsgate Victoria Hotel v Montefiore (1866)", False, True, 12),
     (", an offer lapses at the end of the stipulated period. Nathan's offer "
      "had already expired; Jamie's late reply was at most a fresh offer, which "
      "Nathan was free to—and did—decline.", False, False, 12)],
]

for parts in app_blocks:
    mixed_para(parts, space_before=0, space_after=7, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ── Conclusion Q1 ─────────────────────────────────────────────────────────────
heading("Conclusion", level=2, size=12, space_before=6)
mixed_para([
    ("No legally binding contract of employment was ever formed between Jamie and "
     "Nathan. Jamie's silence did not constitute valid acceptance, and her "
     "subsequent attempt to accept was made after the offer had lapsed. "
     "Accordingly, Jamie has no legal basis to compel Nathan to honour any "
     "employment agreement.", False, False, 12),
], space_before=0, space_after=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ══════════════════════════════════════════════════════════════════════════════
# QUESTION 2
# ══════════════════════════════════════════════════════════════════════════════
heading("Question 2: Whether Jamie Is Entitled to the Additional $200 "
        "Per Month", level=1, size=14, space_before=12)

# ── Issue Q2 ──────────────────────────────────────────────────────────────────
heading("Issue", level=2, size=12, space_before=8)
mixed_para([
    ("The issue is whether Nathan's oral promise to pay Jamie an additional $200 "
     "per month in exchange for managing extra client accounts is enforceable. "
     "The core question concerns ", False, False, 12),
    ("consideration", False, True, 12),
    (": whether Jamie provided any fresh legal consideration for that promise, "
     "given that managing client accounts may already fall within her existing "
     "contractual duties.", False, False, 12),
], space_before=0, space_after=8, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ── Rule Q2 ───────────────────────────────────────────────────────────────────
heading("Rule", level=2, size=12, space_before=6)

rule2_paras = [
    [("Consideration", True, False, 12),
     (" is essential for a binding contract. Per ", False, False, 12),
     ("Currie v Misa (1875)", False, True, 12),
     (", it is some right, interest or benefit accruing to one party, or some "
      "forbearance, detriment or loss undertaken by the other. A bare promise "
      "without consideration is unenforceable.", False, False, 12)],

    [("The general rule is that ", False, False, 12),
     ("performance of an existing contractual duty does not constitute "
      "good consideration", True, False, 12),
     (" for a new promise. In ", False, False, 12),
     ("Stilk v Myrick (1809)", False, True, 12),
     (", sailors were promised additional wages if they sailed a short-handed "
      "ship home; the court held that because sailing the ship home was already "
      "their contractual obligation, they had provided no fresh consideration, "
      "and the promise was unenforceable.", False, False, 12)],

    [("However, two exceptions may apply. First, where a party ", False, False, 12),
     ("exceeds their existing duty", True, False, 12),
     (", the excess performance can constitute valid consideration: ", False, False, 12),
     ("Hartley v Ponsonby (1857)", False, True, 12),
     (". Second, under the ", False, False, 12),
     ("practical benefit doctrine", True, False, 12),
     (" established in ", False, False, 12),
     ("Williams v Roffey Bros & Nicholls (Contractors) Ltd [1991]", False, True, 12),
     (", even performance of an existing duty can support a new promise where "
      "the promisor derives a real practical benefit or avoids a disbenefit, "
      "provided the promise was freely given without economic duress.", False, False, 12)],
]

for parts in rule2_paras:
    mixed_para(parts, space_before=0, space_after=6, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ── Application Q2 ────────────────────────────────────────────────────────────
heading("Application", level=2, size=12, space_before=6)

app2_blocks = [
    [("Under the general rule in ", False, False, 12),
     ("Stilk v Myrick", False, True, 12),
     (", if managing client accounts was already within Jamie's job description, "
      "her agreement to handle more accounts is mere performance of an existing "
      "duty. She would provide no fresh consideration, rendering Nathan's oral "
      "promise unenforceable.", False, False, 12)],

    [("However, two exceptions may favour Jamie. First, under ", False, False, 12),
     ("Hartley v Ponsonby", False, True, 12),
     (", if the additional accounts were substantially greater in volume or "
      "complexity than her contracted scope, the surplus effort constitutes "
      "fresh consideration beyond her existing obligation.", False, False, 12)],

    [("Second, even if the accounts fell within her general duties, the "
      "practical benefit doctrine in ", False, False, 12),
     ("Williams v Roffey Bros [1991]", False, True, 12),
     (" may apply. Nathan avoided the cost of hiring additional staff, "
      "preserved client relationships, and maintained studio efficiency—"
      "tangible benefits he would not otherwise have secured. Nathan's promise "
      "was made voluntarily with no evidence of economic duress, closely "
      "mirroring the facts in ", False, False, 12),
     ("Williams v Roffey Bros", False, True, 12),
     (" where additional payment was upheld because the promisor derived a real "
      "practical benefit.", False, False, 12)],
]

for parts in app2_blocks:
    mixed_para(parts, space_before=0, space_after=7, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ── Conclusion Q2 ─────────────────────────────────────────────────────────────
heading("Conclusion", level=2, size=12, space_before=6)
mixed_para([
    ("If the additional client accounts fell squarely within Jamie's original "
     "contractual duties and conferred no practical benefit on Nathan beyond "
     "what he was already entitled to, the promise is unenforceable under "
     "Stilk v Myrick. However, if Jamie can establish that the extra workload "
     "exceeded her contracted obligations (", False, False, 12),
    ("Hartley v Ponsonby", False, True, 12),
    (") or that Nathan obtained a distinct practical benefit from her "
     "agreement (", False, False, 12),
    ("Williams v Roffey Bros", False, True, 12),
    ("), Nathan's oral promise is supported by good consideration and Jamie is "
     "entitled to the additional $200 per month.", False, False, 12),
], space_before=0, space_after=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

# ══════════════════════════════════════════════════════════════════════════════
# REFERENCE LIST
# ══════════════════════════════════════════════════════════════════════════════
heading("References", level=1, size=14, space_before=12)

cases = [
    "Currie v Misa (1875) LR 10 Ex 153.",
    "Felthouse v Bindley (1862) 142 ER 1037.",
    "Fisher v Bell [1961] 1 QB 394.",
    "Hartley v Ponsonby (1857) 7 E&B 872.",
    "Harvey v Facey [1893] AC 552.",
    "Hyde v Wrench (1840) 49 ER 132.",
    "Pharmaceutical Society of Great Britain v Boots Cash Chemists (Southern) Ltd "
    "[1952] 2 QB 795.",
    "Preston Corporation Sdn Bhd v Edward Leong & Ors [1982] 2 MLJ 22.",
    "Ramsgate Victoria Hotel Co v Montefiore (1866) LR 1 Ex 109.",
    "Stilk v Myrick (1809) 170 ER 1168.",
    "Williams v Roffey Bros & Nicholls (Contractors) Ltd [1991] 1 QB 1.",
]

for case in cases:
    ref_p = doc.add_paragraph(style="Normal")
    ref_p.paragraph_format.left_indent     = Inches(0.5)
    ref_p.paragraph_format.first_line_indent = Inches(-0.5)
    ref_p.paragraph_format.space_after     = Pt(4)
    ref_p.paragraph_format.alignment       = WD_ALIGN_PARAGRAPH.LEFT
    run = ref_p.add_run(case)
    run.font.size = Pt(11)
    run.italic = True

# ── Save ──────────────────────────────────────────────────────────────────────
output_path = "/workspace/Commercial_Law_Assessment2.docx"
doc.save(output_path)
print(f"Document saved: {output_path}")
