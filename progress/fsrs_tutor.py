#!/usr/bin/env python3
"""FSRS scheduling for Socratic tutoring on OCR A Level Biology A (H420) spec points.

Each spec point is one FSRS card. After the tutor checks a spec point, it logs a
grade (again / hard / good / easy); FSRS then works out when that spec point is
next due, so review questions come back just before you would forget them.

State lives in progress/fsrs_state.json; every command that changes it also
updates the FSRS columns in progress/OCR_Biology_H420_progress.xlsx.

Usage:
  python progress/fsrs_tutor.py review 5.1.1(b) good --note "explained diffusion unprompted"
  python progress/fsrs_tutor.py due [--module 5] [--all]
  python progress/fsrs_tutor.py status 5.1.1(b)
  python progress/fsrs_tutor.py sync
"""
import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

from fsrs import Card, Rating, Scheduler
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
STATE = HERE / "fsrs_state.json"
XLSX = HERE / "OCR_Biology_H420_progress.xlsx"
GRADES = {"again": Rating.Again, "hard": Rating.Hard, "good": Rating.Good, "easy": Rating.Easy}


def new_scheduler():
    # No minute-level learning steps: a tutoring session already re-tests within the
    # session, so FSRS only needs to schedule the gaps between sessions (in days).
    return Scheduler(desired_retention=0.9, learning_steps=(), relearning_steps=())


def load():
    if STATE.exists():
        d = json.loads(STATE.read_text())
        sched = Scheduler.from_dict(d["scheduler"])
        cards = {k: Card.from_dict(v) for k, v in d["cards"].items()}
        return sched, cards, d["log"]
    return new_scheduler(), {}, []


def save(sched, cards, log):
    STATE.write_text(json.dumps({
        "scheduler": sched.to_dict(),
        "cards": {k: c.to_dict() for k, c in sorted(cards.items())},
        "log": log,
    }, indent=2) + "\n")


def spec_points():
    ws = load_workbook(XLSX)["Spec points"]
    return {ws.cell(r, 1).value: ws.cell(r, 4).value for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value}


def naive(dt):
    return dt.astimezone(timezone.utc).replace(tzinfo=None) if dt else None


def sync(sched, cards, log):
    wb = load_workbook(XLSX)
    ws, sm = wb["Spec points"], wb["Summary"]
    F = "Arial"
    hdr_font = Font(name=F, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="375623")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(top=thin, bottom=thin, left=thin, right=thin)
    heads = [("Next review due", 17), ("Stability (days)", 11), ("Difficulty (1-10)", 11), ("Last reviewed", 17),
             ("Reviews", 9), ("Lapses", 8), ("Recall chance now", 11), ("Due now?", 9)]
    for i, (h, w) in enumerate(heads, 9):
        c = ws.cell(1, i, h)
        c.font, c.fill = hdr_font, hdr_fill
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = w

    # FSRS-6 forgetting curve: R = (1 + FACTOR * t / S) ^ DECAY, t = days since last review.
    decay = -sched.parameters[20]
    factor = 0.9 ** (1 / decay) - 1
    sm["H4"], sm["I4"] = "FSRS parameter", "Value"
    for cell in (sm["H4"], sm["I4"]):
        cell.font, cell.fill = hdr_font, hdr_fill
    sm["H5"], sm["I5"] = "Forgetting-curve decay", decay
    sm["H6"], sm["I6"] = "Forgetting-curve factor", factor
    sm["H7"], sm["I7"] = "Desired retention", sched.desired_retention
    sm["H8"] = "Source: py-fsrs default FSRS-6 parameters (w20), written by progress/fsrs_tutor.py sync."
    for r in range(5, 9):
        sm.cell(r, 8).font = Font(name=F, italic=(r == 8))
        sm.cell(r, 9).font = Font(name=F)
    sm["I5"].number_format = sm["I6"].number_format = "0.0000"
    sm["I7"].number_format = "0%"
    sm.column_dimensions["H"].width = 26
    sm.column_dimensions["I"].width = 10

    reps = {}
    for e in log:
        reps.setdefault(e["ref"], [0, 0])
        reps[e["ref"]][0] += 1
        reps[e["ref"]][1] += e["grade"] == "again"
    for r in range(2, ws.max_row + 1):
        ref = ws.cell(r, 1).value
        card = cards.get(ref)
        vals = [None] * 6
        if card:
            n, lapses = reps.get(ref, (0, 0))
            vals = [naive(card.due), round(card.stability, 2), round(card.difficulty, 2), naive(card.last_review), n, lapses]
        for i, v in enumerate(vals, 9):
            ws.cell(r, i).value = v
        ws.cell(r, 15).value = (f'=IF(J{r}="","",(1+Summary!$I$6*MAX(0,NOW()-L{r})/J{r})^Summary!$I$5)')
        ws.cell(r, 16).value = f'=IF(I{r}="","",IF(I{r}<=NOW(),"DUE",""))'
        for i in range(9, 17):
            c = ws.cell(r, i)
            c.font, c.border = Font(name=F), border
            c.alignment = Alignment(vertical="top", horizontal="center")
        ws.cell(r, 9).number_format = ws.cell(r, 12).number_format = "yyyy-mm-dd hh:mm"
        ws.cell(r, 15).number_format = "0%"
    ws.auto_filter.ref = f"A1:P{ws.max_row}"

    # "Due now" column on the Summary table.
    sm["G4"] = "Due for review"
    sm["G4"].font, sm["G4"].fill = hdr_font, hdr_fill
    r = 5
    while sm.cell(r, 1).value and sm.cell(r, 1).value != "All modules":
        sm.cell(r, 7).value = f"=COUNTIFS('Spec points'!$B$2:$B${ws.max_row},A{r},'Spec points'!$P$2:$P${ws.max_row},\"DUE\")"
        sm.cell(r, 7).font, sm.cell(r, 7).border = Font(name=F), border
        r += 1
    sm.cell(r, 7).value = f"=SUM(G5:G{r - 1})"
    sm.cell(r, 7).font, sm.cell(r, 7).border = Font(name=F, bold=True), border
    sm.column_dimensions["G"].width = 14
    wb.save(XLSX)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    rv = sub.add_parser("review")
    rv.add_argument("ref")
    rv.add_argument("grade", choices=GRADES)
    rv.add_argument("--note", default="")
    du = sub.add_parser("due")
    du.add_argument("--module")
    du.add_argument("--all", action="store_true", help="also list reviewed points that are not yet due")
    st = sub.add_parser("status")
    st.add_argument("ref")
    sub.add_parser("sync")
    a = ap.parse_args()

    sched, cards, log = load()
    now = datetime.now(timezone.utc)
    if a.cmd == "review":
        points = spec_points()
        if a.ref not in points:
            sys.exit(f"Unknown spec ref {a.ref!r}. Refs look like 5.1.1(b).")
        card, _ = sched.review_card(cards.get(a.ref, Card()), GRADES[a.grade], now)
        cards[a.ref] = card
        log.append({"ref": a.ref, "grade": a.grade, "time": now.isoformat(timespec="seconds"), "note": a.note})
        save(sched, cards, log)
        sync(sched, cards, log)
        days = (card.due - now).total_seconds() / 86400
        print(f"{a.ref}: {a.grade} -> next due {card.due:%Y-%m-%d %H:%M} UTC (in {days:.1f} days), "
              f"stability {card.stability:.2f} d, difficulty {card.difficulty:.2f}")
    elif a.cmd == "due":
        rows = []
        for ref, card in cards.items():
            if a.module and not ref.startswith(a.module):
                continue
            if card.due <= now or a.all:
                rows.append((card.due, ref, sched.get_card_retrievability(card, now)))
        if not rows:
            print("Nothing due.")
        for due, ref, r in sorted(rows):
            flag = "DUE" if due <= now else "   "
            print(f"{flag} {ref:10} due {due:%Y-%m-%d %H:%M} UTC  recall chance now {r:.0%}")
    elif a.cmd == "status":
        card = cards.get(a.ref)
        if not card:
            print(f"{a.ref}: never reviewed")
        else:
            print(f"{a.ref}: due {card.due:%Y-%m-%d %H:%M} UTC, stability {card.stability:.2f} d, "
                  f"difficulty {card.difficulty:.2f}, recall chance now {sched.get_card_retrievability(card, now):.0%}")
            for e in log:
                if e["ref"] == a.ref:
                    print(f"  {e['time']}  {e['grade']:5}  {e['note']}")
    elif a.cmd == "sync":
        sync(sched, cards, log)
        print("Spreadsheet synced.")


if __name__ == "__main__":
    main()
