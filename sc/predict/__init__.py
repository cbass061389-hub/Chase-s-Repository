"""Predictive production schedule for HIE.

Four questions, in order:

* **What happened?**  ``history`` rebuilds every PO line's life at HIE — PO
  submitted, HIE start, 25 / 75 / 100 % complete, original PI date — and lists
  the similar orders placed while it was still in the queue.
* **Why?**  ``history`` splits each line's slip into days HIE lost on its own
  and days consumed by later orders HIE built first.
* **What will happen?**  ``forecast`` schedules every unscheduled unit twice:
  plan frozen, and plan handled the way we have historically handled it.
* **What changed since last run?**  ``snapshots`` archives the inputs and diffs
  them, so quantity edits and re-dates become measured facts instead of a proxy.
"""
