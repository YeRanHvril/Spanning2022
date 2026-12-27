# -*- coding: utf-8 -*-
import re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

LATIN = "Times New Roman"
EAST = "宋体"
HEAD = "黑体"
CENTER = WD_ALIGN_PARAGRAPH.CENTER
JUSTIFY = WD_ALIGN_PARAGRAPH.JUSTIFY
LEFT = WD_ALIGN_PARAGRAPH.LEFT

# ---------------------------------------------------------------- helpers
def set_fonts(run, latin=LATIN, east=EAST):
    run.font.name = latin
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:eastAsia"), east)


def add_run(p, text, size=10.5, bold=False, italic=False, underline=False,
            latin=LATIN, east=EAST):
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.underline = underline
    set_fonts(r, latin, east)
    return r


def add_para(doc, text="", size=10.5, bold=False, italic=False, align=JUSTIFY,
             before=0, after=3, indent=0, first_indent=0, line=1.25,
             east=EAST, latin=LATIN, keep_with_next=False, keep_together=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if indent:
        pf.left_indent = Cm(indent)
    if first_indent:
        pf.first_line_indent = Cm(first_indent)
    pf.keep_with_next = keep_with_next
    pf.keep_together = keep_together
    if text:
        add_run(p, text, size=size, bold=bold, italic=italic, east=east, latin=latin)
    return p


def add_rich(doc, parts, size=10.5, align=JUSTIFY, before=0, after=3,
             indent=0, line=1.25):
    """parts: list of (text, dict) where dict may contain bold/italic/underline."""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if indent:
        pf.left_indent = Cm(indent)
    for text, fmt in parts:
        add_run(p, text, size=size, bold=fmt.get("bold", False),
                italic=fmt.get("italic", False),
                underline=fmt.get("underline", False),
                east=fmt.get("east", EAST), latin=fmt.get("latin", LATIN))
    return p


def add_marked(doc, text, size=10.5, align=JUSTIFY, before=0, after=3,
               indent=0, line=1.25, bold=False, keep_with_next=False,
               keep_together=False):
    """[[xxx]] renders as underlined text."""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if indent:
        pf.left_indent = Cm(indent)
    pf.keep_with_next = keep_with_next
    pf.keep_together = keep_together
    for tok in re.split(r"(\[\[.*?\]\])", text):
        if not tok:
            continue
        if tok.startswith("[[") and tok.endswith("]]"):
            add_run(p, tok[2:-2], size=size, underline=True, bold=bold)
        else:
            add_run(p, tok, size=size, bold=bold)
    return p


def shade_cell(cell, color="F2F2F2"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def set_col_widths(table, widths_cm):
    for row in table.rows:
        for idx, w in enumerate(widths_cm):
            row.cells[idx].width = Cm(w)


def fill_cell(cell, text, size=10.5, bold=False, align=CENTER):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    add_run(p, text, size=size, bold=bold)


def add_field(p, code):
    r = p.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = code
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    r._r.append(fld1); r._r.append(instr); r._r.append(fld2)


def page_setup(doc, footer_text=True):
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.3)
    sec.right_margin = Cm(2.3)
    normal = doc.styles["Normal"]
    normal.font.name = LATIN
    normal.font.size = Pt(10.5)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), LATIN)
    rFonts.set(qn("w:hAnsi"), LATIN)
    rFonts.set(qn("w:eastAsia"), EAST)
    if footer_text:
        fp = sec.footer.paragraphs[0]
        fp.alignment = CENTER
        add_run(fp, "第 ", size=9)
        add_field(fp, "PAGE")
        add_run(fp, " 页 / 共 ", size=9)
        add_field(fp, "NUMPAGES")
        add_run(fp, " 页", size=9)


def hrule(doc, space_before=2, space_after=6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "808080")
    pbdr.append(bottom)
    pPr.append(pbdr)

# ---------------------------------------------------------------- content
WORD_BANK = ["ingredient", "viable", "morale", "derive", "hue", "optimum",
             "surpass", "obstacle", "engrossed", "transitory", "hypothesis", "tangible"]

SECTION_A = [
    (1, "Quinine was, for many years, the only ____________ treatment for malaria.", "viable"),
    (2, "Many modern drugs ____________ from compounds first found in plants.", "derive"),
    (3, "No synthetic colour developed later has managed to ____________ the commercial success of mauve.", "surpass"),
    (4, "The children were so ____________ in their make-believe world that they did not hear the bell.", "engrossed"),
    (5, "If play were simply exercise, the ____________ amount of play would vary from species to species.", "optimum"),
    (6, "The skills-training ____________ was seriously weakened by evidence from playful kittens.", "hypothesis"),
    (7, "A critical ____________ in the success of hotels is maintaining superior performance from employees.", "ingredient"),
    (8, "Low pay and poor working conditions damaged employee ____________ and attitudes.", "morale"),
    (9, "A ____________ relic seems real simply because it can be touched.", "tangible"),
    (10, "One source of bias in museum displays is the ____________ nature of historical materials.", "transitory"),
]

SECTION_B = [
    (11, "The laboratory where the young chemist worked was [[run-down]] but still functional.",
     ["recently constructed", "in a state of disrepair", "unusually spacious", "difficult to reach"], "B"),
    (12, "Perkin’s teacher encouraged him to attend lectures given by [[eminent]] scientists of the day.",
     ["elderly", "ambitious", "distinguished", "controversial"], "C"),
    (13, "When mauve became fashionable, the public [[clamoured]] for more of the new dye.",
     ["called loudly", "waited patiently", "asked politely", "paid gladly"], "A"),
    (14, "Young animals at play seem [[carefree]], yet the activity is costly in energy.",
     ["carefully planned", "free from worry", "highly competitive", "physically demanding"], "B"),
    (15, "The kittens’ early play had no significant effect on their hunting [[prowess]] in later life.",
     ["territory", "appetite", "speed", "skill"], "D"),
    (16, "HRM practices should be designed to [[foster]] constructive relations with employees.",
     ["prevent", "delay", "encourage", "examine"], "C"),
    (17, "Good managers aim at [[drawing out]] the full potential of their staff.",
     ["writing down", "giving up", "looking into", "bringing out"], "D"),
    (18, "The information panels made little sense to the [[lay]] visitor.",
     ["non-professional", "wealthy", "elderly", "foreign"], "A"),
    (19, "Theme parks are [[undergoing]] far-reaching changes as they address serious social issues.",
     ["resisting", "experiencing", "predicting", "avoiding"], "B"),
    (20, "Curators must [[steer]] a narrow course between evidence and entertainment.",
     ["block", "widen", "navigate", "abandon"], "C"),
]

PASSAGE_ONE = [
    ("A", "Hospitality has one of the highest staff turnover rates of any industry. In some hotel chains more than half of all front-line employees leave within twelve months of being hired. Managers have traditionally blamed pay, arguing that workers move to competitors for higher wages. Yet a growing body of research suggests that the causes of resignation often lie elsewhere than pay — and that the remedies may be correspondingly cheaper."),
    ("B", "The clearest framework for understanding the problem remains Herzberg’s two-factor theory, first proposed in 1959. Herzberg distinguished between “hygiene factors” — pay, job security, working conditions and company policy — and “motivators” — achievement, recognition, responsibility and the opportunity to grow. Hygiene factors, he argued, cannot create satisfaction; they can only prevent dissatisfaction. A hotel that raises wages may therefore reduce complaints without increasing commitment. Motivators work in the opposite way: when they are present, employees are genuinely engaged, but their absence does not necessarily produce complaint."),
    ("C", "A survey of more than 400 hotel employees lends support to this distinction. When leavers were asked to rank the reasons for their departure, salary came fourth: lack of recognition topped the list, followed by unsocial hours and a feeling of being “invisible” to senior managers. Staff who reported that their managers noticed good work were twice as likely to remain with the company as those who did not. Interestingly, this effect was strongest among employees in their first two years — precisely the group most likely to resign."),
    ("D", "Training produced more ambiguous results. Opportunities to learn a new skill predicted retention strongly among employees under thirty, but only when the training led somewhere: a qualification, a wider role, or a visible promotion. Where courses were offered with no prospect of advancement, they seemed to raise expectations that the job could not satisfy, and frustration rose accordingly. Development, in other words, must be part of a career rather than a substitute for one."),
    ("E", "Perhaps the most practical finding concerns fairness. Money appears to matter less in absolute terms than in relative terms. Employees who discovered that new recruits were paid more than experienced staff were more likely to resign than those who were simply low-paid but believed the system to be fair. Perceived unfairness, the researchers concluded, damages morale in a way that a straightforward pay rise cannot repair. Their recommendation was not to abandon pay bargaining, but to make pay systems transparent and to link any increase to public recognition of the people who earn it."),
    ("F", "None of this means that hotels can solve the problem with kind words alone. But it does suggest that the most effective retention strategies are not always the most expensive. A manager who knows how to draw out the potential of a junior receptionist may keep that employee longer than a competitor who merely offers slightly more money."),
]

PASSAGE_TWO = [
    ("A", "The public museum as we know it was a product of the nineteenth century. Its guiding idea was that objects should be collected, catalogued and preserved, and its displays reflected this priority. Rooms were filled with rows of glass cases in which objects were packed closely together, much like a storehouse. Arrangements of this kind were convenient for scholars, who wished to compare subtle differences in design, but they were of little use to the ordinary visitor, to whom one case looked much like the next. Labels were written by specialists for specialists, and the museum remained, in effect, the private domain of the researcher."),
    ("B", "Since the 1980s this model has been challenged by the rise of what is usually called the heritage industry. Visitors are now invited to “experience” the past rather than merely inspect it. At sites such as the Jorvik Centre in York, reconstructed streets, sounds and smells surround the visitor; elsewhere, costumed guides and re-enactments bring historical events to life. Attendance at such attractions has grown rapidly, and many traditional museums have responded by borrowing their techniques."),
    ("C", "Critics are unimpressed. They describe the new attractions as an intolerable vulgarisation of history, in which entertainment displaces scholarship and a past that never existed is reconstructed for the paying public. The “authenticity” claimed by such sites, they argue, is largely an illusion: the buildings are modern, the costumes approximate, and the script is written to please rather than to inform."),
    ("D", "Defenders of the heritage industry reply that the criticism is based on a false distinction. No display, however scholarly, is neutral: every exhibition reflects choices about what to include, what to omit and how to explain it. A reconstruction that is vivid may teach a visitor more than a dusty case containing an object whose purpose is never explained. Moreover, if professional interpreters do not offer an account of the past, visitors will construct their own, drawing on misconceptions and prejudices that are likely to be far more misleading."),
    ("E", "The real difficulty, however, may be neither entertainment nor scholarship but money. Heritage sites are expensive to run, and few of them cover their costs from admission charges alone. Sponsors and commercial partners therefore influence what is displayed and how. The pressure to attract visitors can push interpretation towards the sensational, and controversial aspects of the past may be quietly removed in case they offend a paying audience."),
    ("F", "The question, then, is not whether museums should entertain — they always have — but where the line is drawn. The most successful sites use dramatic techniques without altering the evidence, and they make clear to visitors what is known, what is inferred and what is invented. When entertainment and accuracy conflict, accuracy must prevail; otherwise the public is being told a comfortable story rather than being shown the past."),
]

QUESTIONS = [
    (21, "What is the main idea of the passage?",
     ["Pay is the single most important cause of staff turnover.",
      "Training is the only effective way to retain hotel employees.",
      "Staff turnover can be reduced by addressing inexpensive, non-financial factors.",
      "Hotels should replace experienced staff with new recruits."], "C"),
    (22, "According to Herzberg’s theory as described in Paragraph B, which of the following is true of “hygiene factors”?",
     ["can prevent dissatisfaction but cannot produce satisfaction.",
      "create satisfaction whenever they are improved.",
      "include recognition, responsibility and achievement.",
      "are relevant only to managers at the top level."], "A"),
    (23, "In the survey described in Paragraph C, which reason was ranked first by employees who left?",
     ["Low salary", "Unsocial working hours", "Lack of training", "Lack of recognition"], "D"),
    (24, "The phrase “this effect” in Paragraph C refers to",
     ["the influence of salary levels on resignation.",
      "the connection between managers’ recognition and staff staying.",
      "the difference between new and experienced employees.",
      "the rise in wages offered by competing hotels."], "B"),
    (25, "According to Paragraph D, training that offers no prospect of advancement may",
     ["raise expectations that the job cannot satisfy.",
      "discourage employees from attending courses.",
      "reduce the cost of recruiting new staff.",
      "improve retention among older employees."], "A"),
    (26, "What does Paragraph E suggest about pay?",
     ["The absolute level of pay matters more than fairness.",
      "Employees care only about the amount they earn.",
      "Pay systems should be kept secret from staff.",
      "Perceived unfairness does more damage than low pay."], "D"),
    (27, "Which of the following best describes the author’s view in the final paragraph?",
     ["Kind words alone can solve the problem of turnover.",
      "Raising pay is the only reliable solution.",
      "Cheaper strategies may work better than simply raising wages.",
      "Hotels should stop training junior receptionists."], "C"),
    (28, "What was characteristic of museum displays in the nineteenth century?",
     ["They were designed primarily for ordinary visitors.",
      "Objects were arranged mainly for scholarly study.",
      "Actors recreated historical scenes for the public.",
      "Exhibits were selected by commercial sponsors."], "B"),
    (29, "The word “storehouse” (Paragraph A) is used to suggest that early museums",
     ["were carefully protected from theft.",
      "were extremely popular with the public.",
      "treated objects as things to keep rather than to explain.",
      "sold copies of their exhibits to visitors."], "C"),
    (30, "According to Paragraph B, heritage attractions became popular because",
     ["they offered visitors an immersive experience.",
      "they charged much lower entrance fees.",
      "they employed more university scholars.",
      "they displayed a larger number of objects."], "A"),
    (31, "The critics in Paragraph C believe that heritage attractions",
     ["are too expensive for ordinary families.",
      "employ too few professional actors.",
      "ignore the needs of foreign tourists.",
      "present an invented past as if it were real."], "D"),
    (32, "In Paragraph D, defenders of the heritage industry argue that traditional museums",
     ["are completely free from bias.",
      "should be replaced by theme parks.",
      "also make selective choices about what to display.",
      "are more entertaining than heritage sites."], "C"),
    (33, "What does the author identify as the main threat to accurate interpretation (Paragraph E)?",
     ["The shortage of trained historians.",
      "Commercial pressure to generate income.",
      "The high cost of actors’ costumes.",
      "Visitors’ lack of education."], "B"),
    (34, "The phrase “where the line is drawn” (Paragraph F) most nearly means",
     ["how much entertainment is acceptable.",
      "where the museum building is located.",
      "how visitors are asked to queue.",
      "when the site is open to the public."], "A"),
    (35, "Which of the following best states the author’s conclusion?",
     ["Entertainment should be banned from museums altogether.",
      "Museums should imitate theme parks as closely as possible.",
      "Visitors should be discouraged from visiting heritage sites.",
      "Evidence must take priority when it conflicts with entertainment."], "D"),
]

PARAPHRASE = [
    ("But perhaps the most fascinating of all Perkin’s reactions to his find was his nearly instant recognition that the new dye had commercial possibilities.", "Unit 1, Paragraph 7"),
    ("Those who are professionally engaged in the art of interpreting history are thus in a difficult position, as they must steer a narrow course between the demands of “evidence” and “attractiveness”.", "Unit 4, Paragraph 4"),
]

TRANSLATION_CN = ("长期以来，博物馆被看作存放历史文物的仓库。参观者只能隔着玻璃观看展品，很少有人真正理解展品背后的故事。"
                  "近年来，这种情况正在悄然改变。越来越多的博物馆借助互动技术和场景再现，让观众仿佛置身于历史之中。"
                  "批评者担心，过分追求娱乐效果会损害历史的真实性；支持者则认为，只有激发公众的兴趣，历史才能为更多人所理解。"
                  "对博物馆来说，关键在于在证据与吸引力之间取得平衡。")

# ---------------------------------------------------------------- exam doc
def build_exam(path):
    doc = Document()
    page_setup(doc)
    doc.core_properties.title = "通用英语进阶 仿真试题（Units 1-4, Text A）"

    add_para(doc, "通用英语进阶 · 仿真试题", size=18, bold=True, align=CENTER, after=4)
    add_para(doc, "Units 1–4（Text A）", size=12, bold=True, align=CENTER, after=2)
    add_para(doc, "满分 100 分　　建议用时 120 分钟", size=10.5, align=CENTER, after=2)
    add_para(doc, "姓名：______________　　班级：______________　　学号：______________　　得分：__________",
             size=10.5, align=CENTER, after=2)
    hrule(doc, 4, 8)

    # Part I
    add_para(doc, "Part I　Vocabulary (40 points)", size=13.5, bold=True, before=2, after=2, align=LEFT, keep_with_next=True)
    add_para(doc, "Questions in the vocabulary part are based on Text A in Units 1–4.",
             size=9.5, italic=True, after=6, align=LEFT)

    add_para(doc, "Section A　(20 points)", size=11.5, bold=True, before=2, after=2, align=LEFT)
    add_para(doc, "Directions: Complete the following statements by selecting suitable words from the Word Bank. "
                  "Each word can be used only ONCE. There are TWO extra words.",
             size=10, italic=True, after=4, align=JUSTIFY)

    add_para(doc, "Word Bank", size=10.5, bold=True, align=CENTER, after=2)
    table = doc.add_table(rows=2, cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, w in enumerate(WORD_BANK):
        cell = table.cell(i // 6, i % 6)
        fill_cell(cell, w, size=10.5)
    set_col_widths(table, [2.7] * 6)
    add_para(doc, "", size=4, after=2)

    for num, sentence, _ in SECTION_A:
        p = doc.add_paragraph()
        p.alignment = JUSTIFY
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.3
        p.paragraph_format.left_indent = Cm(0.85)
        p.paragraph_format.first_line_indent = Cm(-0.85)
        add_run(p, f"{num}.  ", size=10.5)
        add_run(p, sentence, size=10.5)

    # Section B
    add_para(doc, "Section B　(20 points)", size=11.5, bold=True, before=10, after=2, align=LEFT)
    add_para(doc, "Directions: Choose the word or phrase that can replace the underlined part without changing "
                  "the basic meaning of the original sentence (the best synonym).",
             size=10, italic=True, after=4, align=JUSTIFY)

    for num, sentence, options, _ in SECTION_B:
        add_marked(doc, f"{num}.  " + sentence, before=5, after=1,
                   keep_with_next=True, keep_together=True)
        for k, (letter, opt) in enumerate(zip("ABCD", options)):
            add_para(doc, f"{letter}. {opt}", size=10.5, indent=1.0, after=0, line=1.2,
                     keep_with_next=(k < 3), keep_together=True)

    # Part II
    add_para(doc, "Part II　Reading Comprehension (30 points)", size=13.5, bold=True, before=14, after=2, align=LEFT, keep_with_next=True)
    add_para(doc, "Directions: In this section, you will read two passages. After each passage, there are some questions. "
                  "You should answer all the questions and write your answers on the Answer Sheet.",
             size=10, italic=True, after=4, align=JUSTIFY)
    add_para(doc, "Questions 21–35: Choose the right answer from A, B, C or D, and mark the corresponding letter "
                  "on the Answer Sheet.",
             size=10, italic=True, after=6, align=JUSTIFY)

    add_para(doc, "Passage One", size=11.5, bold=True, before=2, after=1, align=LEFT,
             keep_with_next=True)
    add_para(doc, "Why Hotel Staff Leave — and What Keeps Them", size=11, bold=True, after=4,
             align=LEFT, keep_with_next=True)
    for label, text in PASSAGE_ONE:
        add_rich(doc, [(label + ". ", {"bold": True}), (text, {})], after=4)

    add_para(doc, "", size=4, after=2)
    for num, stem, options, _ in QUESTIONS[:7]:
        add_marked(doc, f"{num}.  {stem}", before=6, after=1,
                   keep_with_next=True, keep_together=True)
        for k, (letter, opt) in enumerate(zip("ABCD", options)):
            add_para(doc, f"{letter}. {opt}", size=10.5, indent=1.0, after=0, line=1.2,
                     keep_with_next=(k < 3), keep_together=True)

    add_para(doc, "Passage Two", size=11.5, bold=True, before=10, after=1, align=LEFT,
             keep_with_next=True)
    add_para(doc, "The Past for Sale", size=11, bold=True, after=4, align=LEFT,
             keep_with_next=True)
    for label, text in PASSAGE_TWO:
        add_rich(doc, [(label + ". ", {"bold": True}), (text, {})], after=4)

    add_para(doc, "", size=4, after=2)
    for num, stem, options, _ in QUESTIONS[7:]:
        add_marked(doc, f"{num}.  {stem}", before=6, after=1,
                   keep_with_next=True, keep_together=True)
        for k, (letter, opt) in enumerate(zip("ABCD", options)):
            add_para(doc, f"{letter}. {opt}", size=10.5, indent=1.0, after=0, line=1.2,
                     keep_with_next=(k < 3), keep_together=True)

    # Part III
    add_para(doc, "Part III　Paraphrase (10 points)", size=13.5, bold=True, before=14, after=2, align=LEFT, keep_with_next=True)
    add_para(doc, "Directions: Please paraphrase the following two sentences. (5 points each)",
             size=10, italic=True, after=6, align=JUSTIFY)
    for idx, (sent, _) in enumerate(PARAPHRASE, 1):
        add_para(doc, f"({idx})  {sent}", before=4, after=8, indent=0.6)

    # Part IV
    add_para(doc, "Part IV　Translation (20 points)", size=13.5, bold=True, before=10, after=2, align=LEFT, keep_with_next=True)
    add_para(doc, "Directions: Please translate the following passage into English. Your marks will be based on "
                  "the choice of words, sentence varieties, cohesion, coherence and translation skills.",
             size=10, italic=True, after=6, align=JUSTIFY)
    p = add_para(doc, TRANSLATION_CN, size=11, first_indent=0.74, line=1.6, after=6)

    add_para(doc, "", size=6)
    add_para(doc, "— 试卷结束 —", size=9, align=CENTER, before=10, after=2)

    doc.save(path)

# ---------------------------------------------------------------- key doc
PART_I_SOURCE = {
    "viable": ("Unit 1, ¶4", "the only viable medical treatment for malaria"),
    "derive": ("Unit 1, ¶4", "The drug is derived from the bark of the cinchona tree"),
    "surpass": ("Unit 1, ¶4", "demand for the drug was surpassing the available supply"),
    "engrossed": ("Unit 2, ¶1", "Children engrossed in a make-believe world"),
    "optimum": ("Unit 2, ¶3", "the optimum time for playing"),
    "hypothesis": ("Unit 2, ¶4", "the skills-training hypothesis"),
    "ingredient": ("Unit 3, ¶1", "A critical ingredient in the success of hotels"),
    "morale": ("Unit 3, ¶4", "compromised employee morale and attitudes"),
    "tangible": ("Unit 4, ¶1", "a tangible relic seems ipso facto real"),
    "transitory": ("Unit 4, ¶6", "the transitory nature of the materials themselves"),
    "run-down": ("Unit 1, ¶1", "a chance stumbling upon a run-down, yet functional, laboratory"),
    "eminent": ("Unit 1, ¶2", "the eminent scientist Michael Faraday"),
    "clamour": ("Unit 1, ¶9", "The public clamoured for more."),
    "carefree": ("Unit 2, ¶1", "a carefree and exuberant way to pass the time"),
    "prowess": ("Unit 2, ¶4", "no significant effect on their hunting prowess in later life"),
    "foster": ("Unit 3, ¶4", "designed to foster constructive relations with employees"),
    "draw out": ("Unit 3, ¶4", "developing and drawing out the full potential of people"),
    "lay": ("Unit 4, ¶1", "made little sense to the lay visitor"),
    "undergo": ("Unit 4, ¶4", "Theme parks are undergoing other changes, too"),
    "steer": ("Unit 4, ¶4", "steer a narrow course between the demands of ‘evidence’ and ‘attractiveness’"),
}

SECTION_A_NOTES = {
    1: "“only viable”意为“唯一可行的”，与原文“the only viable medical treatment for malaria”一致。optimum 表示“最佳的”，与 only 连用语义重复、逻辑不通；hue 为名词，不能作定语。",
    2: "derive from 为固定搭配，“来源于”。主语 drugs 为复数，动词用原形，语法与语义均成立。其余各词均不能与 from 构成此义搭配。",
    3: "manage to do sth 后接动词原形；surpass 意为“超过、胜过”，与 the commercial success 搭配自然。原文对应“demand ... was surpassing the available supply”。",
    4: "be engrossed in 意为“全神贯注于”，与后半句“没有听见铃声”形成因果呼应。原文为“Children engrossed in a make-believe world”。",
    5: "optimum amount 意为“最佳数量”，与“因物种而异”搭配合理。原文“the optimum time for playing”可作参照；viable 不修饰 amount。",
    6: "hypothesis 意为“假说”，the skills-training hypothesis 正是原文 Unit 2 第 4 段的术语。morale 意为“士气”，与“被小猫的实验证据削弱”不能搭配。",
    7: "a critical ingredient 意为“关键要素”，为原文 Unit 3 首句的核心搭配。obstacle 意为“障碍”，与 in the success 语义矛盾。",
    8: "employee morale 意为“员工士气”，为固定搭配；原文为“compromised employee morale and attitudes”。其他选项均不能与 damaged ... and attitudes 并列搭配。",
    9: "tangible 意为“有形的、可触摸的”，与句末 can be touched 直接呼应。原文为“a tangible relic seems ipso facto real”。",
    10: "transitory nature 意为“短暂性、转瞬即逝的特点”，与“史料难以长期保存”的上下文一致。原文为“the transitory nature of the materials themselves”。",
}

TARGET_BASE = {
    "clamoured": "clamour",
    "drawing out": "draw out",
    "undergoing": "undergo",
}

SECTION_B_NOTES = {    11: ("B", "run-down 意为“破旧失修的”，与 in a state of disrepair 同义。A、C、D 分别表示“新建”“宽敞”“难找”，均与原文“虽破旧但可用”不符。"),
    12: ("C", "eminent 意为“杰出的、著名的”，与 distinguished 同义。elderly（年长的）、ambitious（有雄心的）、controversial（有争议的）均不能替换。"),
    13: ("A", "clamour 意为“大声要求、喧嚷”，与 call loudly（大声呼吁、要求）同义，且都能与 for more 搭配；原文“The public clamoured for more.” B、C、D 分别表示耐心等待、礼貌询问、欣然付款，均改变原意。"),
    14: ("B", "carefree 意为“无忧无虑的”，与 free from worry 同义；原文“a carefree and exuberant way to pass the time”。其余三项均与原词义相反或无关。"),
    15: ("D", "prowess 意为“高超技艺、本领”，此处指捕猎本领，与 skill 同义。territory（领地）、appetite（食欲）、speed（速度）虽可与 hunting 搭配，但改变了原意。"),
    16: ("C", "foster 意为“培养、促进”，与 encourage 同义；原文“foster constructive relations with employees”。prevent、delay、examine 均与语境相反或无关。"),
    17: ("D", "draw out 意为“引出、发挥出（潜力）”，与 bring out 同义；原文“drawing out the full potential of people”。"),
    18: ("A", "lay 作形容词意为“非专业的、外行的”，与 non-professional 同义；原文“the lay visitor”。wealthy、elderly、foreign 均非该词含义。"),
    19: ("B", "undergo 意为“经历、经受”，与 experience 同义；原文“Theme parks are undergoing other changes”。resisting、predicting、avoiding 均不符。"),
    20: ("C", "steer a course 意为“把握方向、沿着……路线前进”，与 navigate 同义；原文“steer a narrow course between ...”。block、widen、abandon 均改变原意。"),
}

Q_NOTES = {
    21: ("C", "主旨题。全文由“离职原因并非高薪”切入，依次讨论认可、培训与公平等低成本因素，末段点明“最有效的留人策略未必最昂贵”，故 C 正确。A 与第一、三段相反；B、D 无依据。"),
    22: ("A", "细节题。B 段第 3—4 句：“Hygiene factors ... cannot create satisfaction; they can only prevent dissatisfaction.” 故 A 正确。B 与原文相反；C 把 motivators 的内容混入 hygiene factors；D 无依据。"),
    23: ("D", "细节题。C 段第 2 句：salary came fourth: lack of recognition topped the list ... 即“缺乏认可”排在首位，故选 D。"),
    24: ("B", "指代题。C 段第 3—4 句：受到经理关注的员工留任可能性是其他人的两倍，“this effect”即指这一关联，故选 B。"),
    25: ("A", "细节题。D 段第 3 句：“they seemed to raise expectations that the job could not satisfy”，故 A 正确。B、C、D 均与原文不符。"),
    26: ("D", "推理题。E 段指出薪酬的“相对公平”比“绝对水平”更重要，且“Perceived unfairness ... damages morale in a way that a straightforward pay rise cannot repair”，故 D 正确。A 与原文相反；B、C 无依据（原文主张透明，而非保密）。"),
    27: ("C", "观点题。F 段：最有效的留人策略未必最昂贵；懂得发挥下属潜力的经理，比只多给一点钱的竞争者更能留住员工。故 C 正确。A、B 表述绝对化；D 无依据。"),
    28: ("B", "细节题。A 段：展柜密集排列“convenient for scholars ... but of little use to the ordinary visitor”，说明十九世纪博物馆以学者研究为主，故选 B。"),
    29: ("C", "词义题。A 段把旧式博物馆比作 storehouse，并强调其“收藏、编目、保存”而不重视解释，故 C 正确。A、B、D 均非该比喻的含义。"),
    30: ("A", "细节题。B 段：观众被邀请去“experience”过去，重建的街道、声音与气味环绕观众，属于沉浸式体验，故选 A。"),
    31: ("D", "细节题。C 段：批评者认为这些场所“reconstructed a past that never existed”，即把虚构的过去当作真实呈现，故选 D。"),
    32: ("C", "细节题。D 段：任何展览都不是中立的，“every exhibition reflects choices about what to include, what to omit”，故传统博物馆同样有选择性，选 C。A 与原文相反；B、D 无依据。"),
    33: ("B", "推理题。E 段：真正的难题是资金，赞助商与商业伙伴影响展示内容，吸引观众的压力使解说趋向耸人听闻，故 B 正确。"),
    34: ("A", "词义题。F 段“not whether museums should entertain ... but where the line is drawn”，讨论的是娱乐与学术之间的分寸，即“娱乐到什么程度可以接受”，故选 A。"),
    35: ("D", "结论题。F 段末句：“When entertainment and accuracy conflict, accuracy must prevail.” 故 D 正确。A、B、C 均过度或歪曲。"),
}

PART_III_MODEL = [
    ("参考译文一", "What was most remarkable about Perkin’s response to his discovery was that he realised almost at once that the new dye could be profitable.",
     ["“the most fascinating of all Perkin’s reactions”译为“最令人惊叹/最了不起的是……的反应”；",
      "“his find”指 his discovery，须译出；",
      "“nearly instant recognition”体现为“几乎立刻意识到”；",
      "“had commercial possibilities”须落到“有商业前景/能赚钱”，不能只译成“有可能性”；",
      "整句无语义增减，句式通顺。"], 5),
    ("参考译文二", "People whose job is to interpret history are therefore in a difficult position, because they must keep a delicate balance between the demands of “evidence” and those of “attractiveness”.",
     ["“Those who are professionally engaged in the art of interpreting history”译为“以诠释历史为业的人/专业历史诠释者”；",
      "“are thus in a difficult position”中的 thus 须体现因果；",
      "“steer a narrow course”译为“走一条窄路/小心把握分寸”，不可直译为“驾驶”；",
      "“the demands of ‘evidence’ and ‘attractiveness’”须体现“证据（真实性）”与“吸引力（可看性）”两种要求的张力；",
      "整句逻辑关系清楚，表达自然。"], 5),
]

TRANSLATION_REF = ("For a long time, museums were regarded as storehouses for historical relics. Visitors could only look at "
                   "the exhibits through glass, and few of them really understood the stories behind the objects. In recent years, "
                   "however, this situation has been quietly changing. More and more museums are making use of interactive "
                   "technology and re-enactments so that visitors feel as if they were actually in the past. Critics worry that an "
                   "excessive pursuit of entertainment will damage the authenticity of history, while supporters argue that history "
                   "can be understood by more people only when the interest of the public is aroused. For museums, the key lies in striking "
                   "a balance between evidence and attractiveness.")

KEY_PHRASES = [
    ("被看作", "be regarded as / be seen as"),
    ("存放……的仓库", "a storehouse for ..."),
    ("隔着玻璃", "through glass"),
    ("很少有人真正理解", "few of them really understood"),
    ("悄然改变", "change quietly / be quietly changing"),
    ("互动技术", "interactive technology"),
    ("场景再现", "re-enactment(s) / reconstructed scenes"),
    ("仿佛置身于历史之中", "feel as if they were in the past"),
    ("过分追求娱乐效果", "an excessive pursuit of entertainment"),
    ("损害历史的真实性", "damage the authenticity of history"),
    ("激发公众的兴趣", "arouse the interest of the public"),
    ("关键在于", "the key lies in"),
    ("取得平衡", "strike a balance"),
    ("在证据与吸引力之间", "between evidence and attractiveness"),
]


def build_key(path):
    doc = Document()
    page_setup(doc)
    doc.core_properties.title = "通用英语进阶 仿真试题 参考答案与解析"

    add_para(doc, "通用英语进阶 · 仿真试题", size=17, bold=True, align=CENTER, after=2)
    add_para(doc, "Units 1–4（Text A）参考答案与解析", size=12, bold=True, align=CENTER, after=2)
    add_para(doc, "满分 100 分", size=10, align=CENTER, after=4)
    hrule(doc, 2, 8)

    # 一、答案速查
    add_para(doc, "一、答案速查", size=13, bold=True, before=2, after=4, align=LEFT)

    add_para(doc, "Part I　Section A（选词填空，每题 2 分）", size=10.5, bold=True, before=2, after=2, align=LEFT)
    t = doc.add_table(rows=2, cols=5)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (num, _, ans) in enumerate(SECTION_A):
        fill_cell(t.cell(idx // 5, idx % 5), f"{num}. {ans}", size=10)
    set_col_widths(t, [3.2] * 5)

    add_para(doc, "Part I　Section B（同义替换，每题 2 分）", size=10.5, bold=True, before=8, after=2, align=LEFT)
    t = doc.add_table(rows=2, cols=5)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (num, _, _, ans) in enumerate(SECTION_B):
        fill_cell(t.cell(idx // 5, idx % 5), f"{num}. {ans}", size=10)
    set_col_widths(t, [3.2] * 5)

    add_para(doc, "Part II　Reading Comprehension（每题 2 分）", size=10.5, bold=True, before=8, after=2, align=LEFT)
    t = doc.add_table(rows=2, cols=8)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (num, _, _, ans) in enumerate(QUESTIONS):
        r, c = idx // 8, idx % 8
        fill_cell(t.cell(r, c), f"{num}. {ans}", size=9.5)
    set_col_widths(t, [2.0] * 8)
    add_para(doc, "注：Part II 共 15 题，21—27 题对应 Passage One，28—35 题对应 Passage Two。",
             size=9, after=4)

    # 二、Part I 详解
    add_para(doc, "二、Part I 词汇详解", size=13, bold=True, before=12, after=4, align=LEFT)
    add_para(doc, "Section A（每题 2 分）", size=11, bold=True, before=2, after=3, align=LEFT)

    for num, sentence, ans in SECTION_A:
        unit, src = PART_I_SOURCE[ans]
        add_para(doc, f"{num}. {ans}　（{unit}）", size=10.5, bold=True, before=5, after=1, align=LEFT)
        add_para(doc, "原文：" + src + "。", size=9.5, italic=True, after=1, indent=0.5)
        add_para(doc, "解析：" + SECTION_A_NOTES[num], size=10, after=2, indent=0.5)
    add_para(doc, "干扰项说明：hue（色调）与 obstacle（障碍）均不能与各空前后词语搭配，也无法使句意成立，"
                  "故为两个多余词；词库中 10 个答案词各使用一次，符合题目要求。",
             size=10, before=4, after=2)

    add_para(doc, "Section B（每题 2 分）", size=11, bold=True, before=10, after=3, align=LEFT)
    for num, sentence, options, ans in SECTION_B:
        letter, note = SECTION_B_NOTES[num]
        target = re.search(r"\[\[(.*?)\]\]", sentence).group(1)
        unit, src = PART_I_SOURCE[TARGET_BASE.get(target, target)]
        add_para(doc, f"{num}. {ans}　{target}　（{unit}）", size=10.5, bold=True, before=5, after=1, align=LEFT)
        add_para(doc, "原文：" + src + "。", size=9.5, italic=True, after=1, indent=0.5)
        add_para(doc, "解析：" + note, size=10, after=2, indent=0.5)

    # 三、Part II 详解
    add_para(doc, "三、Part II 阅读理解详解（每题 2 分）", size=13, bold=True, before=12, after=4, align=LEFT)
    for num, stem, options, ans in QUESTIONS:
        letter, note = Q_NOTES[num]
        add_para(doc, f"{num}. {ans}", size=10.5, bold=True, before=5, after=1, align=LEFT)
        add_para(doc, note, size=10, after=2, indent=0.5)

    # 四、Part III
    add_para(doc, "四、Part III Paraphrase 参考答案（每题 5 分）", size=13, bold=True, before=12, after=4, align=LEFT)
    for idx, (title, model, points, total) in enumerate(PART_III_MODEL, 1):
        add_para(doc, f"第（{idx}）句", size=11, bold=True, before=6, after=2, align=LEFT)
        add_para(doc, "原句：" + PARAPHRASE[idx - 1][0], size=10, italic=True, after=2, indent=0.5)
        add_para(doc, title + "：" + model, size=10.5, after=3, indent=0.5)
        add_para(doc, "评分要点（每点 1 分，共 5 分）：", size=10, bold=True, after=1, indent=0.5)
        for k, pt in enumerate(points, 1):
            add_para(doc, f"（{k}）{pt}", size=9.5, after=0, indent=1.0)
    add_para(doc, "说明：只要意思准确、语法正确、句式有所转换即可得分；仅替换个别单词而未改变句式者，酌情扣 1—2 分。",
             size=9.5, italic=True, before=4, after=2)

    # 五、Part IV
    add_para(doc, "五、Part IV Translation 参考译文与评分（20 分）", size=13, bold=True, before=12, after=4, align=LEFT)
    add_para(doc, "参考译文：", size=10.5, bold=True, after=2, align=LEFT)
    box = doc.add_table(rows=1, cols=1)
    box.style = "Table Grid"
    cell = box.cell(0, 0)
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = JUSTIFY
    p.paragraph_format.line_spacing = 1.35
    add_run(p, TRANSLATION_REF, size=10.5)
    shade_cell(cell, "F7F7F7")

    add_para(doc, "评分建议（共 20 分）：", size=10.5, bold=True, before=8, after=2, align=LEFT)
    rubric = [
        ("信息完整、准确（8 分）", "六个信息点：博物馆旧定位、观众隔玻璃观看、近年变化、互动技术与场景再现、批评者与支持者的分歧、结论（平衡）。每漏译或误译一处扣 1—2 分。"),
        ("词汇选择与搭配（4 分）", "storehouse, relics, interactive technology, re-enactment, authenticity, arouse interest, strike a balance 等表达使用恰当。"),
        ("句式多样性（3 分）", "能使用被动语态、定语从句、让步/对比结构、only 引导的部分倒装等，句式有变化而不单一。"),
        ("衔接与连贯（3 分）", "however, while, as a result, for museums 等衔接自然，语篇连贯。"),
        ("语法与拼写（2 分）", "时态、主谓一致、冠词、拼写基本无误；每两处明显错误扣 1 分，扣完为止。"),
    ]
    for head, body in rubric:
        add_para(doc, "· " + head + "：" + body, size=10, after=2, indent=0.3)

    add_para(doc, "关键词提示：", size=10.5, bold=True, before=6, after=2, align=LEFT)
    half = (len(KEY_PHRASES) + 1) // 2
    t = doc.add_table(rows=half, cols=2)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i in range(half):
        row = t.rows[i]
        fill_cell(row.cells[0], KEY_PHRASES[i][0] + "　→　" + KEY_PHRASES[i][1], size=9.5, align=LEFT)
        if i + half < len(KEY_PHRASES):
            fill_cell(row.cells[1], KEY_PHRASES[i + half][0] + "　→　" + KEY_PHRASES[i + half][1], size=9.5, align=LEFT)
        else:
            fill_cell(row.cells[1], "", size=9.5)
    set_col_widths(t, [8.2, 8.2])

    # 六、命题说明与复核
    add_para(doc, "六、命题说明与复核记录", size=13, bold=True, before=12, after=4, align=LEFT)
    add_para(doc, "1. 结构对齐：Part I 40 分（Section A 10×2＋Section B 10×2）、Part II 30 分（15×2，题号 21—35）、"
                  "Part III 10 分（2×5）、Part IV 20 分，合计 100 分；题号连续，与真题版式一致。",
             size=10, after=3, indent=0.3)
    add_para(doc, "2. 词汇范围：Part I 全部 22 个词（20 个考点词＋hue、obstacle 两个干扰词）均取自 Unit 1—4 Text A 词汇表，"
                  "无超纲词；阅读与翻译为原创语料，话题分别对应 Unit 3（员工激励）与 Unit 4（博物馆与历史呈现），"
                  "并复现各单元 Text A 的核心表达。",
             size=10, after=3, indent=0.3)
    add_para(doc, "3. 答案复核：Section A 逐空代入检验，10 个答案词在词库中各出现一次，且仅有一个词能使该句语法与语义同时成立；"
                  "hue、obstacle 代入任一空均不成立。Section B 每题仅一个选项与画线部分构成同义替换，其余三项或词性不符、或语义偏离。"
                  "阅读 15 题均可回溯到原文具体段落，干扰项均与原文信息相反或无据。",
             size=10, after=3, indent=0.3)
    add_para(doc, "4. 答案分布：Part II 为 A 4 题、B 3 题、C 4 题、D 4 题；Part I Section B 为 A 2 题、B 3 题、C 3 题、D 2 题，"
                  "避免答案集中于同一选项。",
             size=10, after=3, indent=0.3)

    # 双向细目表
    add_para(doc, "附：双向细目表", size=10.5, bold=True, before=8, after=3, align=LEFT)
    t = doc.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["板块", "题型", "题号", "分值"]
    for i, h in enumerate(headers):
        fill_cell(t.cell(0, i), h, size=10, bold=True)
        shade_cell(t.cell(0, i), "EDEDED")
    rows = [
        ("Part I Section A", "选词填空（词库 12 选 10）", "1—10", "20"),
        ("Part I Section B", "同义替换（四选一）", "11—20", "20"),
        ("Part II", "阅读理解（两篇，四选一）", "21—35", "30"),
        ("Part III", "句子改写", "2 句", "10"),
        ("Part IV", "汉译英", "1 篇", "20"),
        ("合计", "—", "35 题＋2 句＋1 篇", "100"),
    ]
    for r in rows:
        row = t.add_row()
        for i, v in enumerate(r):
            fill_cell(row.cells[i], v, size=9.5, align=LEFT if i == 1 else CENTER)
    set_col_widths(t, [4.2, 6.6, 3.4, 2.2])

    add_para(doc, "（说明：本卷为依据教材与真题题型自行编写的仿真练习，非官方试题。）",
             size=9, italic=True, before=6, after=0)

    doc.save(path)


if __name__ == "__main__":
    exam_path = "/workspace/通用英语进阶_仿真试题_Unit1-4.docx"
    key_path = "/workspace/通用英语进阶_仿真试题_Unit1-4_参考答案与解析.docx"
    build_exam(exam_path)
    build_key(key_path)
    print("saved:", exam_path)
    print("saved:", key_path)
