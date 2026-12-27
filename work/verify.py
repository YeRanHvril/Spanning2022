# -*- coding: utf-8 -*-
import re
import docx
from collections import Counter

U1A = """run-down|stumble upon|eminent|grasp|viable|derive|mentor|surpass|synthetic|substitute|pupil|coal|sludge|tar|incorporate|textile|dye|glandular|mucus|outrageously|hue|backdrop|patent|flatter|mauve|clamour|stain|microbe|vaccine""".split("|")
U2A = """engrossed|make-believe|cub|tease|carefree|exuberant|juvenile|predator|cavort|hiccup|indulge|wag|superficially|in earnest|socialise|respiratory|endurance|optimum|suckling|hypothesis|at first glance|manoeuvre|simplistic|behavioural|ecologist|predatory|prowess|playfulness|stimulus|mould|devote|modify|intense|coyote|markedly|unpredictable|kaleidoscope|aggression|stimulation|cognitive|reciprocity|specialised|flexibility|bout|nerve cell|enhance|peer|exam-oriented""".split("|")
U3A = """hospitality|turnover|ingredient|superior|accomplish|invest in|acquire|retain|originate|work-life balance|by contrast|address|emphasise|possess|capability|competitor|competitive advantage|recognition|dominate|underdeveloped|substance|foster|constructive|managerial|draw out|recurring|cite|compensation|inadequate|morale|compromise|demonstrate|oblige|succinctly|retention|inherently|predisposition|obstacle|sophisticated|inspire|competent|beneficial|favourable|context|job security|dissatisfaction|fulfil|reduction|motivator|themed restaurant|align|delicate|simultaneously|appropriate|adopt""".split("|")
U4A = """infallible|testimony|relic|conviction|objective|artefact|alter|chronicle|veracity|tangible|subtle|lay|heritage|re-enactment|vivid|intolerable|vulgarisation|distinction|evaporate|authenticity|undergo|recreate|asset|interpret|steer|misconception|prejudice|inevitable|transitory|dwelling|inhabitant|stroll|nostalgia""".split("|")

TEXT_A = set(U1A + U2A + U3A + U4A)

# import data from build script without rebuilding
import importlib.util
spec = importlib.util.spec_from_file_location("be", "/workspace/work/build_exam.py")
be = importlib.util.module_from_spec(spec)
spec.loader.exec_module(be)

errors = []

# 1. word range
part1_words = set(be.WORD_BANK) | {w for _, _, w in be.SECTION_A}
for num, sent, opts, ans in be.SECTION_B:
    t = re.search(r"\[\[(.*?)\]\]", sent).group(1)
    part1_words.add(be.TARGET_BASE.get(t, t))
missing = sorted(w for w in part1_words if w not in TEXT_A)
print("Part I words not in Text A lists:", missing or "none")
if missing:
    errors.append("out-of-scope words")

# 2. bank vs answers
bank = be.WORD_BANK
answers = [w for _, _, w in be.SECTION_A]
print("bank size:", len(bank), "| answers:", len(answers), "| unique answers:", len(set(answers)))
print("answers in bank and used once:", all(bank.count(a) == 1 for a in answers))
print("extra words:", sorted(set(bank) - set(answers)))
if len(bank) != 12 or len(set(answers)) != 10 or not all(bank.count(a) == 1 for a in answers):
    errors.append("bank/answers mismatch")

# 3. answer distributions
sb = "".join(ans for _, _, _, ans in be.SECTION_B)
rq = "".join(ans for _, _, _, ans in be.QUESTIONS)
print("Section B answers:", sb, Counter(sb))
print("Reading answers:", rq, Counter(rq))
if len(be.QUESTIONS) != 15 or [n for n, _, _, _ in be.QUESTIONS] != list(range(21, 36)):
    errors.append("question numbering")

# 4. each Section B has exactly one correct option key & 4 options
for num, sent, opts, ans in be.SECTION_B:
    assert len(opts) == 4 and ans in "ABCD", num
for num, stem, opts, ans in be.QUESTIONS:
    assert len(opts) == 4 and ans in "ABCD", num

# 5. points
print("points total:", 10*2 + 10*2 + 15*2 + 2*5 + 20)

# 6. key doc contains every answer
d = docx.Document("/workspace/通用英语进阶_仿真试题_Unit1-4_参考答案与解析.docx")
full = "\n".join(p.text for p in d.paragraphs)
tbl = "\n".join(c.text for t in d.tables for r in t.rows for c in r.cells)
allkey = full + "\n" + tbl
miss_key = [f"{n}. {a}" for n, _, a in [(x[0], x[1], x[2]) for x in be.SECTION_A] if f"{n}. {a}" not in allkey]
print("Section A entries missing in key:", miss_key or "none")

# 7. exam doc should not leak answers
e = docx.Document("/workspace/通用英语进阶_仿真试题_Unit1-4.docx")
etext = "\n".join(p.text for p in e.paragraphs) + "\n" + "\n".join(c.text for t in e.tables for r in t.rows for c in r.cells)
for probe in ["参考答案", "答案：", "解析："]:
    if probe in etext:
        errors.append("exam leaks: " + probe)
print("exam pages-ish paragraphs:", len(e.paragraphs))
print("ERRORS:", errors or "none")
