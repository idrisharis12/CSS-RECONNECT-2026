#!/usr/bin/env python3
"""Generate the CSSC RE:CONNECT 2026 AGM Physical Mini-Games Report, Dual-Mode Rules & Printable Bingo Card (.docx)."""
from __future__ import annotations

import pathlib

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

OUT_PATH = pathlib.Path("/home/blakie/Work/agm-mini-games/AGM_Mini_Games_Report_and_Rules.docx")

COBALT = RGBColor(0x1B, 0x3B, 0x82)
CHARCOAL = RGBColor(0x0F, 0x17, 0x2A)
MUTED = RGBColor(0x47, 0x55, 0x69)
CORAL = RGBColor(0xB9, 0x1C, 0x1C)
EMERALD = RGBColor(0x04, 0x78, 0x57)
GOLD_DARK = RGBColor(0x92, 0x40, 0x0E)

BINGO_PROMPTS = [
    "Joined a CSSC event in 2026",
    "Has competed in a CTF or hackathon",
    "Uses Linux as a daily driver or VM (Kali / Ubuntu)",
    "First time attending a CSSC AGM",
    "Outgoing 2026 or incoming 2027 CSSC committee member",
    'Knows what "CIA" stands for in cybersecurity',
    "Has visited Level 29 Banquet Hall before today",
    "Pulled an all-nighter for a lab or assignment this semester",
    "Wants to join a CSSC 2027 CTF or workshop",
    "Can name 2+ CSSC 2026 activities from RE:CAP",
    "Has broken their own code or VM right before a deadline",
    "Prefers Red Team (Offense) over Blue Team (Defense)",
    "CSSC High Committee signature (2026 or 2027)",
    "Prefers Blue Team (Defense / SOC) over Red Team",
    "Is a Semester 1 or 2 UniKL MIIT student",
    "Is a senior (Semester 4+) at UniKL MIIT",
    "Knows how to use Wireshark, Nmap, or Burp Suite",
    "Looking forward to the Mi Goreng & Sirap Ice break",
    "Has a cybersecurity cert goal (Sec+, eJPT, OSCP, etc.)",
    "Followed CSSC's official social media page",
    "Plays PC, console, or mobile esports games",
    "Stays at UniKL hostel or commutes via LRT/MRT to MIIT",
    "Has an idea or feedback to share for CSSC 2027",
    "Brought a laptop or wearing dark/techwear today",
    "Met someone from a different batch or programme today",
]


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=85, bottom=85, left=130, right=130) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for edge, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="6") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(13.5 if level == 1 else 11.2)
    run.font.color.rgb = COBALT if level == 1 else CHARCOAL
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="1B3B82"/></w:pBdr>'
        )
        pPr.append(pBdr)


def add_body(doc: Document, text: str, bold_prefix: str = "", space_after: float = 4) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.name = "Calibri"
        r0.font.size = Pt(10.2)
        r0.font.color.rgb = CHARCOAL
    r1 = p.add_run(text)
    r1.font.name = "Calibri"
    r1.font.size = Pt(10.2)
    r1.font.color.rgb = CHARCOAL


def add_bullet(doc: Document, bold_prefix: str, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.08
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.name = "Calibri"
        r0.font.size = Pt(9.7)
        r0.font.color.rgb = CHARCOAL
    r1 = p.add_run(text)
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.7)
    r1.font.color.rgb = CHARCOAL


def style_table(table, col_widths_cm: list[float], headers: list[str], rows: list[list[str]]) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "1B3B82")
        set_cell_margins(cell, top=80, bottom=80, left=110, right=110)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.6)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row_data in enumerate(rows, start=1):
        bg = "F1F5F9" if i % 2 == 0 else "FFFFFF"
        for j, val in enumerate(row_data):
            cell = table.cell(i, j)
            cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=75, bottom=75, left=110, right=110)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(9.4)
            r.font.color.rgb = CHARCOAL
            if j == 0:
                r.bold = True


def build_report() -> None:
    doc = Document()

    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(1.3)
        sec.bottom_margin = Cm(1.3)
        sec.left_margin = Cm(1.6)
        sec.right_margin = Cm(1.6)

    # Title Banner
    title_tbl = doc.add_table(rows=1, cols=1)
    title_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tcell = title_tbl.cell(0, 0)
    tcell.width = Cm(17.8)
    set_cell_shading(tcell, "1B3B82")
    set_cell_margins(tcell, top=170, bottom=170, left=190, right=190)
    tp = tcell.paragraphs[0]
    tp.paragraph_format.space_after = Pt(3)
    tr = tp.add_run("CSSC RE:CONNECT 2026 (AGM) — Physical Mini-Games Operations Report")
    tr.bold = True
    tr.font.name = "Calibri"
    tr.font.size = Pt(15.5)
    tr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    subp = tcell.add_paragraph()
    subp.paragraph_format.space_after = Pt(0)
    subr = subp.add_run(
        "Computer System Security Club (CSSC), UniKL MIIT · Official Rules, Dual-Mode Mechanics & Event Bingo Prompts\n"
        "Programme & Activity Team: Muhammad Idris Haris (Lead, 5222611105) · Ema (Host) · Fahim Syamil · Shafiq Izzudin"
    )
    subr.font.name = "Calibri"
    subr.font.size = Pt(9.6)
    subr.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(6)
    meta_p.paragraph_format.space_after = Pt(6)
    mr = meta_p.add_run(
        "Date: Saturday, 26 December 2026   |   Event: 3:00 PM – 5:00 PM (Games: 3:35 PM – 4:10 PM)   |   "
        "Venue: Banquet Hall, Level 29, UniKL MIIT   |   Participants: 100"
    )
    mr.font.name = "Calibri"
    mr.font.size = Pt(9.3)
    mr.font.color.rgb = MUTED

    # 1. Overview
    add_heading(doc, "1. Activity Lineup Overview & Event Alignment", level=1)
    add_body(
        doc,
        "Aligned with the CSSC RE:CONNECT 2026 Proposal and Job Scope, the Programme & Activity Team coordinates two physical "
        "team-bonding mini-games (35 minutes total) between the High Committee handover (3:35 PM) and the Mi Goreng & Sirap Ice "
        "refreshment break (4:10 PM). Total allocated budget is RM 40.00 for game materials plus RM 30.00 for 6 winner gifts (RM 5.00 each) from CSSC Club Fund."
    )
    ov_headers = ["Item", "Mini-Game 1: Paper Crumble / Uncrumble Relay", "Mini-Game 2: CSSC RE:CONNECT Human Bingo"]
    ov_rows = [
        ["Time Slot", "3:35 PM – 3:50 PM (15 minutes)", "3:50 PM – 4:10 PM (20 minutes)"],
        ["Format", "Dual-mode one-handed physical team relay (Mode A: Unfold Ball -> Sheet; Mode B: Crumple Sheet -> Ball)", "Whole-hall cybersecurity & CSSC social ice-breaker"],
        ["Player Count", "2–4 teams × 5–8 players/team (10–32 active per heat; 2 heats + Grand Final)", "Up to 100 participants simultaneously across Level 29 Banquet Hall"],
        ["Key Equipment", "2 chairs per lane, 80–100 scrap/new A4 sheets (pre-crumpled for Mode A), stopwatch, recycling bag", "100+ printed 5×5 CSSC Bingo cards (Page 3), 100 pens, wireless mic, 6 winner prizes"],
        ["Officials", "Host/Emcee: Ema & Idris | Lane Referees: Fahim Syamil & Shafiq Izzudin", "MC & Verification: Ema & Idris | Floor Marshals: Fahim Syamil & Shafiq Izzudin"],
        ["Reference", "tiktok.com/@mommylen010/video/7718611080636878132 (Mode A Unfold)", "tiktok.com/@http.uti_/video/7533237310914153733"],
    ]
    ov_tbl = doc.add_table(rows=len(ov_rows) + 1, cols=3)
    style_table(ov_tbl, [2.8, 7.5, 7.5], ov_headers, ov_rows)

    # 2. Mini-Game 1: Paper Crumble / Uncrumble Relay (Dual-Mode)
    add_heading(doc, "2. Mini-Game 1: Paper Crumble / Uncrumble Relay (Dual-Mode)", level=1)
    add_body(
        doc,
        "Players race in relay lanes using strictly ONE hand (non-dominant hand locked behind their back). "
        "To match the viral TikTok format while keeping classic relay flexibility, the game supports two distinct modes plus a Grand Final Tie-Breaker:",
        bold_prefix="Overview: "
    )

    add_heading(doc, "2.1 Dual-Mode Gameplay Options", level=2)
    add_bullet(
        doc,
        "Mode A — Unfold-to-Sheet (\"Paper Uncrumble\" / TikTok Mode, @mommylen010): ",
        "Recommended for Heat 1 & Main Event. Start Chair holds a pile of pre-crumpled tight A4 paper balls. "
        "Player grabs 1 crumpled ball with their active hand, holds the other hand behind their back, and opens/flattens "
        "the ball completely in mid-air until all 4 corners are unfolded, then lays the flat sheet neatly onto the Target Chair."
    )
    add_bullet(
        doc,
        "Mode B — Crumple-to-Ball (\"Classic Paper Crumble\" Mode): ",
        "Recommended for Heat 2 or Warm-Up. Start Chair holds a neat stack of flat A4 sheets. "
        "Player grabs 1 flat sheet with their active hand, crumples it in mid-air into a compact tight ball using one hand only, "
        "and drops it onto the Target Chair."
    )
    add_bullet(
        doc,
        "Grand Final / Tie-Breaker Combo (\"Crumple & Unfold\"): ",
        "1v1 team captains start with 1 flat A4 sheet -> crumple it into a tight ball one-handed -> immediately unfold the same ball "
        "back into a flat sheet one-handed -> place it flat on the Target Chair. First captain to finish 2 complete cycles wins."
    )

    add_heading(doc, "2.2 Court Setup & Step-by-Step Flow (Banquet Hall Stage Front)", level=2)
    add_bullet(doc, "2-Chair Lane Layout: ", "Set 2–4 parallel lanes (1.5 m apart) in front of the Banquet Hall stage. Each lane has a Start/Supply Chair and a Target/Drop Chair spaced 1.5–2 meters apart.")
    add_bullet(doc, "Step 1 — Ready Stance: ", "Teams of 5–8 players queue behind their Start Chair with non-dominant hands locked behind their backs.")
    add_bullet(doc, "Step 2 — Single-Item Grab: ", "On Ema's whistle, Player 1 picks up exactly ONE item (1 crumpled ball in Mode A, or 1 flat sheet in Mode B).")
    add_bullet(doc, "Step 3 — Mid-Air One-Handed Action: ", "Unfold completely to a flat sheet (Mode A) or crumple into a tight ball (Mode B) in mid-air without touching body or furniture.")
    add_bullet(doc, "Step 4 — Target Chair Drop & Rotate: ", "Place the finished sheet/ball onto the Target Chair. Once it lands, Player 1 jogs to the back of the queue and Player 2 goes.")

    add_heading(doc, "2.3 Official Rules, Fouls & Penalties (Both Modes)", level=2)
    foul_headers = ["Infraction / Foul", "What Constitutes a Foul", "Official Penalty"]
    foul_rows = [
        ["Two-Handed Assist", "Free hand leaves the back or touches the paper at any point.", "Item is void (0 points); player must discard and take a fresh item."],
        ["Body / Surface Pressing", "Pressing paper against chest, thigh, knee, chair, wall, or floor to flatten/crumple.", "Lane Referee (Fahim/Shafiq) calls 'Foul!'; item does not count."],
        ["Incomplete Unfold (Mode A)", "Sheet placed on Target Chair still has folded corners or remains ball-shaped.", "Does not count until all 4 corners are opened flat with one hand."],
        ["Paper Torn in Half (Mode A)", "Rushing causes the crumpled ball to rip into separate pieces while unfolding.", "Torn sheet is void; player must grab a new crumpled ball."],
        ["Loose Sheet (Mode B)", "Dropping a flat or loosely pinched sheet instead of a compact ball.", "Does not count; player must re-crumple it one-handed."],
        ["Multi-Grab / False Start", "Grabbing 2+ items at once or starting before teammate's paper lands.", "+5 second penalty or 1 valid point deducted."],
    ]
    foul_tbl = doc.add_table(rows=len(foul_rows) + 1, cols=3)
    style_table(foul_tbl, [4.2, 7.6, 6.0], foul_headers, foul_rows)

    add_heading(doc, "2.4 How Winners Are Decided & Tie-Breaker (Winning Team Prize)", level=2)
    add_bullet(doc, "Valid Score Only: ", "At the final whistle, Lane Referees (Fahim Syamil & Shafiq Izzudin) count only valid items on the Target Chair (Mode A: fully unfolded flat untorn sheet; Mode B: tight compact ball; fouled items are removed and score 0).")
    add_bullet(doc, "Heat-to-Final Bracket: ", "Heat 1 (Mode A Unfold) winner and Heat 2 (Mode B Crumple) winner advance to the Grand Final (Combo: Crumple & Unfold). The Grand Final winning team takes the Paper Crumble team prize (1 of the 6 Mini Game Winner Gifts).")
    add_bullet(doc, "1v1 Sudden-Death Tie-Breaker: ", "If tied, each tied team nominates 1 captain to complete 1 full one-handed Crumple -> Unfold cycle; first captain to lay an untorn flat sheet cleanly on the Target Chair wins.")

    # 3. Mini-Game 2: CSSC RE:CONNECT 2026 Human Bingo
    add_heading(doc, "3. Mini-Game 2: CSSC RE:CONNECT 2026 Human Bingo", level=1)
    add_body(
        doc,
        "Connect all 100 CSSC members, outgoing 2026 EXCO, and incoming 2027 committee across Level 29 Banquet Hall by matching "
        "25 club, cybersecurity, and UniKL MIIT life prompts on a 5×5 Bingo card.",
        bold_prefix="Objective: "
    )

    add_heading(doc, "3.1 Capacity, Setup & How to Play", level=2)
    add_bullet(doc, "Participant Capacity & Timer: ", "Up to 100 participants simultaneously across the Banquet Hall (3:50 PM – 4:10 PM), with an active 3–5 minute round timer.")
    add_bullet(doc, "Step 1 — Card Prep: ", "Distribute 1 printed 5×5 CSSC Bingo card (Page 3) and 1 pen per attendee. Write your own Name & Batch/Semester at the top.")
    add_bullet(doc, "Step 2 — Mingle & Verify: ", "Walk around and talk to peers (including outgoing 2026 and incoming 2027 committee). Find someone who genuinely matches a prompt, write their name, and get their initials.")
    add_bullet(doc, "Step 3 — Center Square (#13): ", "The center star square requires a signature from a CSSC High Committee member (2026 or 2027).")
    add_bullet(doc, "Step 4 — Call 'BINGO!' & Live Check: ", "First participants to complete a 5-square line (horizontal, vertical, or diagonal) shout 'BINGO!' and bring their card to Ema & Idris on stage.")

    add_heading(doc, "3.2 Anti-Cheat Rules, How Winners Are Decided & Tie-Breaker (5 Winner Gifts)", level=2)
    add_bullet(doc, "No Self-Signing & Max 1 Square Per Person: ", "You cannot sign your own card, and each attendee may sign at most ONE square on your card.")
    add_bullet(doc, "Top 5 Fastest Within 3–5 Minutes: ", "Host Ema sets a 3–5 minute timer. The 5 fastest participants to complete a valid 5-square line, shout 'BINGO!', and pass verification within the time limit win (5 of the 6 Mini Game Winner Gifts).")
    add_bullet(doc, "Live 5-Person MC Verification: ", "Ema/Idris check 5 unique signatures (valid 2026/2027 High Committee signature if #13 is used) and read all 5 names aloud; all 5 peers must raise their hand to confirm. Invalid lines are voided and the next caller moves up.")
    add_bullet(doc, "Time-Expiry Fallback & Tie-Breaker: ", "If fewer than 5 finish before time expires, remaining slots go to participants with the most unique verified signed squares; simultaneous ties are decided by total signed squares or a 10-second CSSC trivia question (total 6 gifts: 5 Bingo + 1 Crumble team @ RM 5.00 = RM 30.00).")

    # Page 4: Standalone Printable 5x5 Human Bingo Card
    doc.add_page_break()

    b_title = doc.add_paragraph()
    b_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b_title.paragraph_format.space_before = Pt(0)
    b_title.paragraph_format.space_after = Pt(2)
    bt_run = b_title.add_run("CSSC RE:CONNECT 2026 — HUMAN BINGO")
    bt_run.bold = True
    bt_run.font.name = "Calibri"
    bt_run.font.size = Pt(15)
    bt_run.font.color.rgb = COBALT

    b_sub = doc.add_paragraph()
    b_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    b_sub.paragraph_format.space_after = Pt(5)
    bs_run = b_sub.add_run(
        "Banquet Hall, Level 29, UniKL MIIT · 26 Dec 2026  |  Max 1 square per person · No self-signing · First to 5 in a row shouts BINGO!"
    )
    bs_run.font.name = "Calibri"
    bs_run.font.size = Pt(8.8)
    bs_run.font.color.rgb = MUTED

    info_p = doc.add_paragraph()
    info_p.paragraph_format.space_after = Pt(7)
    ir = info_p.add_run("Name: _____________________________________    Batch / Semester / Role: ________________________")
    ir.bold = True
    ir.font.name = "Calibri"
    ir.font.size = Pt(9.8)
    ir.font.color.rgb = CHARCOAL

    bingo_tbl = doc.add_table(rows=6, cols=5)
    bingo_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(bingo_tbl, color="1B3B82", sz="8")
    letters = ["C", "S", "S", "C", "!"]
    for c_idx, letter in enumerate(letters):
        hcell = bingo_tbl.cell(0, c_idx)
        hcell.width = Cm(3.56)
        hcell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(hcell, "1B3B82")
        set_cell_margins(hcell, top=70, bottom=70, left=60, right=60)
        hp = hcell.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_after = Pt(0)
        hr = hp.add_run(letter)
        hr.bold = True
        hr.font.name = "Calibri"
        hr.font.size = Pt(13)
        hr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for idx, prompt in enumerate(BINGO_PROMPTS):
        r_idx = (idx // 5) + 1
        c_idx = idx % 5
        cell = bingo_tbl.cell(r_idx, c_idx)
        cell.width = Cm(3.56)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        is_center = idx == 12
        if is_center:
            set_cell_shading(cell, "FEF3C7")
        else:
            set_cell_shading(cell, "F8FAFC" if (r_idx + c_idx) % 2 == 0 else "FFFFFF")
        set_cell_margins(cell, top=75, bottom=75, left=70, right=70)

        trPr = bingo_tbl.rows[r_idx]._tr.get_or_add_trPr()
        trHeight = OxmlElement("w:trHeight")
        trHeight.set(qn("w:val"), "2050")
        trHeight.set(qn("w:hRule"), "atLeast")
        trPr.append(trHeight)

        p1 = cell.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_before = Pt(2)
        p1.paragraph_format.space_after = Pt(8)
        p1.paragraph_format.line_spacing = 1.06
        r_prompt = p1.add_run(("★ " + prompt) if is_center else prompt)
        r_prompt.bold = True
        r_prompt.font.name = "Calibri"
        r_prompt.font.size = Pt(8.8)
        r_prompt.font.color.rgb = GOLD_DARK if is_center else CHARCOAL

        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_before = Pt(4)
        p2.paragraph_format.space_after = Pt(0)
        r_line = p2.add_run("Name / Sign:\n_________________")
        r_line.font.name = "Calibri"
        r_line.font.size = Pt(8.0)
        r_line.font.color.rgb = MUTED

    # Page 5: Run-of-Show & Budget / Materials Checklist
    doc.add_page_break()
    add_heading(doc, "4. CSSC RE:CONNECT 2026 — Activity Block Run-of-Show", level=1)
    ros_headers = ["Official Time Slot", "Programme Segment", "Programme & Activity Team Actions"]
    ros_rows = [
        ["3:35 PM – 3:40 PM", "Mini Game 1 Briefing", "Ema & Idris project 2D/3D slides (Slide 3); form 2–4 teams; Fahim & Shafiq set 2-chair lanes."],
        ["3:40 PM – 3:50 PM", "Paper Crumble / Uncrumble Relay", "Run Heat 1 (Mode A: Unfold-to-Sheet), Heat 2 (Mode B: Crumple-to-Ball), and 1v1 Captain Final."],
        ["3:50 PM – 3:53 PM", "Transition & Cleanup", "Collect paper sheets/balls into recycling bag; hand out 100 CSSC Bingo cards + pens."],
        ["3:53 PM – 4:10 PM", "CSSC Human Bingo", "100 attendees mingle across Level 29 Banquet Hall; Ema & Idris verify 'BINGO!' claims live."],
        ["4:10 PM – 4:30 PM", "Refreshment Break & Networking", "Welfare Team serves Mi Goreng & Sirap Ice; anonymous member feedback collection."],
        ["4:30 PM – 4:40 PM", "Mini Games Prize-Giving", "Award 6 Mini Game Winner Gifts (RM 5.00 × 6 = RM 30.00) before Lucky Draw (4:40 PM)."],
    ]
    ros_tbl = doc.add_table(rows=len(ros_rows) + 1, cols=3)
    style_table(ros_tbl, [3.4, 4.6, 9.8], ros_headers, ros_rows)

    add_heading(doc, "5. Materials, Budget (RM 40 + RM 30) & Team Readiness Checklist", level=1)
    add_bullet(doc, "Paper Crumble / Uncrumble (within RM 40 Activities Budget): ", "4–8 banquet chairs (2 per lane), 100 A4 sheets (pre-crumple 50 balls before 3:30 PM for Mode A), masking tape, recycling bag.")
    add_bullet(doc, "Human Bingo (within RM 40 Activities Budget): ", "105 printed copies of Page 3 (CSSC RE:CONNECT 2026 Human Bingo), 100 ballpoint pens, MC verification clipboard.")
    add_bullet(doc, "Prizes (RM 30.00 CSSC Club Fund): ", "Confirm 6 Mini Game Winner Gifts (RM 5.00 each) with Treasurer Armand Ariff prior to 3:00 PM.")
    add_bullet(doc, "AV & Technical (with Production Lead Fareez): ", "Load AGM_Mini_Games_Interactive_2D_Slides.html on Banquet Hall projector laptop, test 2D/3D toggles, live timer, and 2 wireless mics.")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_PATH))
    print(f"Saved {OUT_PATH} ({OUT_PATH.stat().st_size} bytes)")


if __name__ == "__main__":
    build_report()
