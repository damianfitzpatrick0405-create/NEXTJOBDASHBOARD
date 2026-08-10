# Next-Job Dashboard (Python version) — v3

## Why status/stopwatch still didn't work in v2

The Status dropdown and Timer button lived in a side panel, and they only
acted on whichever row was currently *selected* in the table. If you
clicked "Start Timer" or picked a Status without first clicking a row to
select it, the code silently did nothing — no error, nothing — which just
looked broken. That's a design bug, not something you did wrong.

**Fixed:** you can now double-click directly on a row's Status or Stopwatch
cell in the table and it acts immediately — no separate "select the row
first" step. I tested this specifically by simulating a double-click with
NOTHING selected beforehand, on both a Status cell and a Stopwatch cell,
and confirmed both work correctly. As a safety net, the old side-panel
controls now also show a clear popup ("Click a job's row first") instead of
silently doing nothing, in case you still reach for those.

## How to use it now

- **Double-click a Status cell** → pick Waiting for Material / Job On Hold /
  Clear from the popup menu that appears right there.
- **Double-click a Stopwatch cell** → starts the timer immediately (row
  turns green); double-click again to stop it and log it to Timesheet.
- **Double-click a Photo cell** → reloads that row's thumbnail.
- Click a row once if you just want to see its photo/details in the side
  panel — that part still works too.
- Click a column header to sort, right-click a header to filter (unchanged
  from v2).

## Setup (unchanged)

1. Install Python 3.9+ (python.org, check "Add to PATH", no admin needed
   with "Install for me only").
2. `pip install --user openpyxl pillow`
3. Put `nextjob_app.py` and `nextjob_logic.py` in the same folder, run:
   `python nextjob_app.py`

Your existing `dashboard_data.db` (if you already ran v2) will carry over
fine — the database schema hasn't changed, just how you interact with it.

## What I tested this time

Directly simulated double-clicking the Status and Stopwatch cells with NO
row pre-selected (the exact scenario that was broken), on real pixel
coordinates from the rendered table, and confirmed both set the status and
start the timer correctly. Also re-ran the v2 regression tests (slow-path
freeze fix, divider-row click safety, normal row selection) to make sure
nothing broke.

Still can't test the real Windows environment or your actual network
drive/folder paths. If this still doesn't do what you expect, tell me
precisely what you clicked and what happened (or didn't) — at this point
exact repro steps will get it fixed faster than another general "didn't
work."

## v3.1 — side panel wasn't showing up

Found and fixed a layout bug: the table area was packed into the window
*before* the side panel, and in Tkinter, whichever widget is packed first
with "expand and fill everything" claims all the available space
immediately — leaving nothing for anything packed after it. The side panel
was there in the code, just squeezed down to nothing. Fixed by packing the
side panel first (it claims its fixed 230px-wide slice on the right), then
the table fills whatever's left. Confirmed this time by actually measuring
the rendered widget size (230x606, not 0) and taking a screenshot — you
should now see, on the right side of every queue tab: a photo box, "Open
Part Folder" / "Reload Photo" buttons, the Status dropdown, and the Timer
button, all directly usable when a row is selected. The double-click
shortcuts on the table itself still work exactly as before.
