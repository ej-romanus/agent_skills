---
name: "socratic-tutor-fsrs"
description: "Socratic tutoring on OCR A Level Biology A (H420) spec points with FSRS spaced repetition deciding when each spec point is re-tested. Use when the user asks to be tutored, quizzed or reviewed on OCR Biology, or to continue their biology tutoring. Builds on socratic-tutor."
---

# Socratic tutor with FSRS scheduling

Follow `socratic-tutor/SKILL.md` for how to teach, question and grade. This skill
adds two things on top of it: a fixed list of subskills (the H420 spec points) and
FSRS scheduling, which replaces "interleave spaced review periodically" with a
schedule computed from each spec point's review history.

## Files

- `progress/OCR_Biology_H420_progress.xlsx`: one row per spec point (ref such as
  `5.1.1(b)`). Columns F-H are the tutor's mastery rating (1-5, blank = never
  tutored), date and notes. Columns I-P are FSRS output; never edit those by hand.
- `progress/fsrs_state.json`: FSRS card state and the full review log.
- `progress/fsrs_tutor.py`: the only way to change FSRS state (needs
  `pip install -r progress/requirements.txt`).
- The user's Anki export holds the reference answer for each spec point. Mark
  against it: the deck path's last part is the spec point, matching column D.

## Session start

1. Run `python progress/fsrs_tutor.py due`. Every spec point listed is due.
2. Due spec points come first, lowest recall chance first. Ask them as unannounced
   spaced-review questions, one per spec point, on a different angle from last time
   (`status <ref>` shows the log). Do not say which spec point it is.
3. When nothing is due, continue the teaching loop on the current focus or start
   new spec points (diagnostic first, as in socratic-tutor).
4. If the user asks for a specific topic, do that; still mention how many points are due.

## Grading each check

After each question is resolved (not after each hint), log one review:

    python progress/fsrs_tutor.py review <ref> <grade> --note "<what they showed or missed>"

| Grade | When |
|---|---|
| again | Wrong, or could not get the key point without being told |
| hard  | Partly right, or right only after narrower follow-up questions |
| good  | Correct and complete without hints |
| easy  | Correct, precise to mark-scheme level, unprompted, and held up under pushback or an edge case |

A question that tests one spec point by applying another is logged against the
spec point it really tested. Points outside the current module that come up in
passing get a note in column H of the spreadsheet, not a review, unless the
question was really about them.

## Mastery rating (column F) vs FSRS

They answer different questions and are kept separate:
- Column F (1-5) is how well the user knows the spec point, set by the
  socratic-tutor evaluation rules. Raise it only on 2+ independent checks with one
  unprompted; lower it after a failed spaced review.
- FSRS decides **when** to ask again. Never change column F because of FSRS output,
  and never skip a due review because column F is high.

## After any change

Run `python progress/fsrs_tutor.py sync` if the spreadsheet was edited, then
recalculate it, commit both progress files and push, so the next session sees the
same state.
