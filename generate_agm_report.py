#!/usr/bin/env python3
"""Generate CSSC RE:CONNECT 2026 AGM Mini-Games Report, Standalone Bingo Card & Hidden Flag Sheet (.docx)."""
from __future__ import annotations

import pathlib

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

OUT_DIR = pathlib.Path("/home/blakie/Work/agm-mini-games")
OUT_REPORT = OUT_DIR / "AGM_Mini_Games_Report_and_Rules.docx"
OUT_BINGO = OUT_DIR / "CSSC_RECONNECT_2026_Human_Bingo_Card.docx"
OUT_FLAG = OUT_DIR / "CSSC_RECONNECT_2026_Hidden_Flag_Sheet.docx"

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


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120) -> None:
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
    p.paragraph_format.space_before = Pt(10 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(13 if level == 1 else 10.8)
    run.font.color.rgb = COBALT if level == 1 else CHARCOAL
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="1B3B82"/></w:pBdr>'
        )
        pPr.append(pBdr)


def add_body(doc: Document, text: str, bold_prefix: str = "", space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.name = "Calibri"
        r0.font.size = Pt(10)
        r0.font.color.rgb = CHARCOAL
    r1 = p.add_run(text)
    r1.font.name = "Calibri"
    r1.font.size = Pt(10)
    r1.font.color.rgb = CHARCOAL


def add_bullet(doc: Document, bold_prefix: str, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1.4)
    p.paragraph_format.line_spacing = 1.07
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.name = "Calibri"
        r0.font.size = Pt(9.6)
        r0.font.color.rgb = CHARCOAL
    r1 = p.add_run(text)
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.6)
    r1.font.color.rgb = CHARCOAL


def style_table(table, col_widths_cm: list[float], headers: list[str], rows: list[list[str]]) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "1B3B82")
        set_cell_margins(cell, top=75, bottom=75, left=105, right=105)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row_data in enumerate(rows, start=1):
        bg = "F1F5F9" if i % 2 == 0 else "FFFFFF"
        for j, val in enumerate(row_data):
            cell = table.cell(i, j)
            cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=70, bottom=70, left=105, right=105)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(9.2)
            r.font.color.rgb = CHARCOAL
            if j == 0:
                r.bold = True


def add_bingo_card_page(doc: Document) -> None:
    """Append the 1-page printable 5x5 CSSC RE:CONNECT 2026 Human Bingo Card."""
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
        "Banquet Hall, Level 29, UniKL MIIT · 26 Dec 2026  |  Goal: 3 BINGO Lines in 5 Mins · Max 1 square per person · No self-signing"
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
    set_cell_margins(tcell, top=155, bottom=155, left=180, right=180)
    tp = tcell.paragraphs[0]
    tp.paragraph_format.space_after = Pt(3)
    tr = tp.add_run("CSSC RE:CONNECT 2026 (AGM) — Physical Mini-Games Operations Report")
    tr.bold = True
    tr.font.name = "Calibri"
    tr.font.size = Pt(15)
    tr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    subp = tcell.add_paragraph()
    subp.paragraph_format.space_after = Pt(0)
    subr = subp.add_run(
        "Computer System Security Club (CSSC), UniKL MIIT · Find The Crumple Flag & CSSC Human Bingo\n"
        "Programme & Activity Team: Muhammad Idris Haris (Lead, 5222611105) · Ema (Host) · Fahim Syamil · Shafiq Izzudin"
    )
    subr.font.name = "Calibri"
    subr.font.size = Pt(9.4)
    subr.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(5)
    meta_p.paragraph_format.space_after = Pt(5)
    mr = meta_p.add_run(
        "Date: Saturday, 26 December 2026   |   Event: 3:00 PM – 5:00 PM (Games: 3:35 PM – 4:10 PM)   |   "
        "Venue: Banquet Hall, Level 29, UniKL MIIT   |   Participants: 100"
    )
    mr.font.name = "Calibri"
    mr.font.size = Pt(9.2)
    mr.font.color.rgb = MUTED

    # 1. Overview
    add_heading(doc, "1. Activity Lineup Overview & Event Alignment", level=1)
    add_body(
        doc,
        "Aligned with the CSSC RE:CONNECT 2026 Proposal and High Committee feedback, the Programme & Activity Team runs two "
        "cybersecurity-themed physical mini-games (35 minutes total) between the High Committee handover (3:35 PM) and the Mi Goreng "
        "& Sirap Ice break (4:10 PM). Budget: RM 40.00 supplies + RM 30.00 for 6 Mini Game Winner Gifts (RM 5.00 each, CSSC Club Fund)."
    )
    ov_headers = ["Item", "Mini-Game 1: Find The Crumple Flag", "Mini-Game 2: CSSC RE:CONNECT Human Bingo"]
    ov_rows = [
        ["Time Slot", "3:35 PM – 3:50 PM (15 minutes)", "3:50 PM – 4:10 PM (20 minutes · 5-min active timer)"],
        ["Format", "Single-mode one-handed CTF relay: unfold crumpled balls to find the hidden Flag paper & race it to the Target Chair", "Whole-hall cybersecurity & CSSC social ice-breaker (Goal: 3 BINGO lines / 15 signatures)"],
        ["Player Count", "2–4 teams × 5–8 players/team (10–32 active per heat; team-based win)", "Up to 100 participants simultaneously across Level 29 Banquet Hall"],
        ["Key Equipment", "2 chairs per lane, many pre-crumpled blank A4 balls + 1 hidden Flag ball per pile, stopwatch, recycling bag", "105 printed 5×5 CSSC Bingo cards (Page 3), 100 pens, wireless mic, 5-min projector timer"],
        ["Officials", "Host/Emcee: Ema & Idris | Lane Referees: Fahim Syamil & Shafiq Izzudin", "MC & Verification: Ema & Idris | Floor Marshals: Fahim Syamil & Shafiq Izzudin"],
    ]
    ov_tbl = doc.add_table(rows=len(ov_rows) + 1, cols=3)
    style_table(ov_tbl, [2.8, 7.5, 7.5], ov_headers, ov_rows)

    # 2. Mini-Game 1: Find The Crumple Flag
    add_heading(doc, "2. Mini-Game 1: Find The Crumple Flag (Team Relay)", level=1)
    add_body(
        doc,
        "A cybersecurity CTF twist on the one-handed paper-unfolding relay (inspired by @mommylen010). "
        "Teams race to open crumpled paper balls using strictly ONE hand until a teammate uncovers the hidden Flag paper and delivers it to the Target Chair.",
        bold_prefix="Objective: "
    )

    add_heading(doc, "2.1 Court Setup & Step-by-Step Gameplay", level=2)
    add_bullet(doc, "2-Chair Lane Setup: ", "Set 2–4 parallel lanes (1.5 m apart) in front of the stage. Start Chair holds a large pile of pre-crumpled A4 balls—most are blank, and ONLY 1 ball in each team's pile contains the printed Flag (CSSC{CRUMPLE_FLAG_FOUND_2026}).")
    add_bullet(doc, "Step 1 — One-Handed Grab: ", "Teams queue behind their Start Chair with non-dominant hands locked behind their backs. On Ema's whistle, Player 1 picks up 1 crumpled ball with their active hand only.")
    add_bullet(doc, "Step 2 — Mid-Air Unfold & Inspect: ", "Holding the free hand behind their back (no chest, leg, or chair pressing), Player 1 opens the ball in mid-air to check if it is blank or contains the Flag.")
    add_bullet(doc, "Step 3 — Run to Target Chair (Even if Blank!): ", "Whether the unfolded sheet is blank OR the Flag, the player MUST run to the Target Chair and place the opened sheet on it, then rotate to the back of the queue so Player 2 can grab the next ball.")
    add_bullet(doc, "Step 4 — Flag Captured = Instant Team Win: ", "The moment a player uncovers the hidden Flag paper, unfolds it one-handed, and places it onto their team's Target Chair, that team wins the round!")

    add_heading(doc, "2.2 Official Rules, Fouls & How Winners Are Decided", level=2)
    foul_headers = ["Infraction / Foul", "What Constitutes a Foul", "Official Penalty"]
    foul_rows = [
        ["Two-Handed Assist", "Free hand leaves the back or touches the paper at any point.", "Item is void; if it was the Flag, team must re-crumple/return it or serve a 5s freeze."],
        ["Body / Surface Pressing", "Pressing paper against chest, thigh, knee, chair, wall, or floor to open it.", "Lane Referee (Fahim/Shafiq) calls 'Foul!'; 5-second freeze penalty."],
        ["Incomplete Unfold / Skip Run", "Dropping a still-crumpled ball or skipping the run to Target Chair on blank sheets.", "Next teammate cannot start until the unfolded sheet is placed on Target Chair."],
        ["Multi-Grab / False Start", "Grabbing 2+ balls at once or starting before teammate places paper on Target Chair.", "Extra balls returned to pile + 5-second team freeze penalty."],
    ]
    foul_tbl = doc.add_table(rows=len(foul_rows) + 1, cols=3)
    style_table(foul_tbl, [4.2, 7.6, 6.0], foul_headers, foul_rows)

    add_bullet(doc, "Team-Based Winner (1 Team Prize): ", "Winners are decided as a TEAM, not individually. First team to cleanly place their unfolded Flag paper onto the Target Chair wins the heat/final (1 of the 6 Mini Game Winner Gifts).")

    # 3. Mini-Game 2: CSSC RE:CONNECT 2026 Human Bingo
    add_heading(doc, "3. Mini-Game 2: CSSC RE:CONNECT 2026 Human Bingo", level=1)
    add_body(
        doc,
        "Connect all 100 CSSC members, outgoing 2026 EXCO, and incoming 2027 committee across Level 29 Banquet Hall by completing 3 BINGO lines (15 unique peer signatures) within a 5-minute timer.",
        bold_prefix="Objective: "
    )

    add_heading(doc, "3.1 Setup, 3-Line Goal & 5-Minute Timer", level=2)
    add_bullet(doc, "Step 1 — Card Prep: ", "Distribute 1 printed 5×5 CSSC Bingo card (Page 3) and 1 pen per attendee. Write your own Name & Batch/Semester at the top.")
    add_bullet(doc, "Step 2 — Mingle for 3 BINGO Lines: ", "When Host Ema starts the 5-minute projector timer (Slide 8), mingle across the hall to complete 3 BINGO lines (horizontal, vertical, or diagonal = 15 squares). Center star (#13) requires a 2026 or 2027 High Committee signature.")
    add_bullet(doc, "Step 3 — Call 'BINGO!' & Verify: ", "Once you have 3 completed lines, rush to Ema & Idris on stage for live verification.")

    add_heading(doc, "3.2 Anti-Cheat Rules & How Winners Are Decided (5 Winner Gifts)", level=2)
    add_bullet(doc, "No Self-Signing & Max 1 Square Per Person: ", "You cannot sign your own card, and each attendee may sign at most ONE square on your card.")
    add_bullet(doc, "Top 5 Fastest Within 5 Minutes: ", "The 5 fastest participants to complete 3 verified BINGO lines within the 5-minute limit win (5 of the 6 Mini Game Winner Gifts). Ema/Idris spot-check names live; invalid lines are voided.")
    add_bullet(doc, "Time-Expiry Fallback & Tie-Breaker: ", "If fewer than 5 participants finish 3 lines before 00:00, remaining slots go to cards with the MOST completed BINGO lines (tie-breaker: total unique signed squares -> 10-second CSSC trivia question).")

    # Page 3: Standalone Printable 5x5 Human Bingo Card
    doc.add_page_break()
    add_bingo_card_page(doc)

    # Page 4: Run-of-Show & Materials Checklist
    doc.add_page_break()
    add_heading(doc, "4. CSSC RE:CONNECT 2026 — Activity Block Run-of-Show", level=1)
    ros_headers = ["Official Time Slot", "Programme Segment", "Programme & Activity Team Actions"]
    ros_rows = [
        ["3:35 PM – 3:40 PM", "Find The Crumple Flag Briefing", "Ema & Idris project 2D/3D Slide 3; form 2–4 teams; Fahim & Shafiq set 2-chair lanes & hide 1 Flag ball per pile."],
        ["3:40 PM – 3:50 PM", "Find The Crumple Flag Relay", "Run heats/final: one-handed unfold, run every opened sheet to Target Chair; first team to land Flag wins."],
        ["3:50 PM – 3:53 PM", "Transition & Cleanup", "Collect paper into recycling bag; hand out 100 CSSC Bingo cards + pens."],
        ["3:53 PM – 4:08 PM", "CSSC Human Bingo (5-Min Timer)", "Run Slide 8 05:00 timer; 100 attendees aim for 3 BINGO lines; Ema & Idris verify Top 5 fastest finishers."],
        ["4:10 PM – 4:30 PM", "Refreshment Break & Networking", "Welfare Team serves Mi Goreng & Sirap Ice; anonymous member feedback collection."],
        ["4:30 PM – 4:40 PM", "Mini Games Prize-Giving", "Award 6 Mini Game Winner Gifts (5 Human Bingo + 1 Find The Crumple Flag Team @ RM 5.00 = RM 30.00)."],
    ]
    ros_tbl = doc.add_table(rows=len(ros_rows) + 1, cols=3)
    style_table(ros_tbl, [3.4, 4.6, 9.8], ros_headers, ros_rows)

    add_heading(doc, "5. Materials, Budget (RM 40 + RM 30) & Team Readiness Checklist", level=1)
    add_bullet(doc, "Find The Crumple Flag (within RM 40 Activities Budget): ", "4–8 banquet chairs (2 per lane), 100+ A4 sheets (print CSSC_RECONNECT_2026_Hidden_Flag_Sheet.docx for the hidden Flag balls; pre-crumple all balls before 3:30 PM), masking tape, recycling bag.")
    add_bullet(doc, "Human Bingo (within RM 40 Activities Budget): ", "105 printed copies of CSSC_RECONNECT_2026_Human_Bingo_Card.docx (for Fahim), 100 ballpoint pens, MC verification clipboard.")
    add_bullet(doc, "Prizes (RM 30.00 CSSC Club Fund): ", "Confirm 6 Mini Game Winner Gifts (RM 5.00 each: 5 Bingo winners + 1 Flag team) with Treasurer Armand Ariff prior to 3:00 PM.")
    add_bullet(doc, "AV & Technical (with Production Lead Fareez): ", "Load https://idrisharis12.github.io/CSS-RECONNECT-2026/ (or local index.html) on Banquet Hall projector laptop, test 2D/3D toggles & Slide 8 5-min Bingo timer.")

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_REPORT))
    print(f"Saved {OUT_REPORT} ({OUT_REPORT.stat().st_size} bytes)")


def build_standalone_bingo_docx() -> None:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(1.3)
        sec.bottom_margin = Cm(1.3)
        sec.left_margin = Cm(1.6)
        sec.right_margin = Cm(1.6)
    add_bingo_card_page(doc)
    doc.save(str(OUT_BINGO))
    print(f"Saved {OUT_BINGO} ({OUT_BINGO.stat().st_size} bytes)")


def build_hidden_flag_docx() -> None:
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.2)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(2.0)

    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(banner, color="B91C1C", sz="18")
    cell = banner.cell(0, 0)
    cell.width = Cm(17.0)
    set_cell_shading(cell, "FEF3C7")
    set_cell_margins(cell, top=550, bottom=550, left=300, right=300)

    p0 = cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(12)
    r0 = p0.add_run("CSSC RE:CONNECT 2026 · MINI-GAME 1")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(16)
    r0.font.color.rgb = COBALT

    p1 = cell.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(14)
    r1 = p1.add_run("🚩 FLAG CAPTURED! 🚩")
    r1.bold = True
    r1.font.name = "Calibri"
    r1.font.size = Pt(36)
    r1.font.color.rgb = CORAL

    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(18)
    r2 = p2.add_run("CSSC{CRUMPLE_FLAG_FOUND_2026}")
    r2.bold = True
    r2.font.name = "Consolas"
    r2.font.size = Pt(22)
    r2.font.color.rgb = CHARCOAL

    p3 = cell.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_after = Pt(0)
    r3 = p3.add_run(
        "RUN THIS SHEET TO YOUR TARGET CHAIR WITH ONE HAND TO WIN!\n"
        "Computer System Security Club (CSSC) · UniKL MIIT · Banquet Hall Level 29"
    )
    r3.bold = True
    r3.font.name = "Calibri"
    r3.font.size = Pt(13)
    r3.font.color.rgb = MUTED

    doc.save(str(OUT_FLAG))
    print(f"Saved {OUT_FLAG} ({OUT_FLAG.stat().st_size} bytes)")


if __name__ == "__main__":
    build_report()
    build_standalone_bingo_docx()
    build_hidden_flag_docx()
