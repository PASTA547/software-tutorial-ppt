# Deterministic GUI automation

**Generic slow Vision Computer Use is prohibited.** Do not use the blue mouse
halo or slow one-click-per-turn vision loops. Drive the real desktop through
Win32 window handles and physical pixels or UI Automation selectors. Use a
batch to execute a verified sequence of actions and confirm the result.

## Inspect, drive, verify

1. Use `list-windows` and select the correct PID, title, and HWND. A title
   selector must resolve to one window. Use a handle when titles overlap.
2. Use `guard-window` on the main application before the run and before each
   capture. It maximizes the target, checks size and foreground PID, and
   checks for windows above it. Move unrelated topmost windows away if blocked.
3. Use `inspect-controls` on the relevant window or dialog. Use the returned
   physical screen rectangle for coordinate clicks and the window-relative
   rectangle for screenshot markup. Re-inspect after a move, zoom, or DPI change.
4. For a ribbon, custom canvas, or virtualized list, inspect
   `pywinauto.Application(backend="uia")` controls. Prefer stable automation
   IDs or validated bounds. A blank Win32 control label is normal for
   some custom controls.
5. Use `bm_click` for a standard enabled Button HWND or `sendinput` for physical
   clicks, double-clicks, and right-clicks. Focus the destination before
   `type-text`; it writes Unicode to the Windows clipboard and pastes into
   the active control. The clipboard will contain the pasted text afterwards.
6. Wait for a dialog handle, enabled control, tool status, or on-disk output
   before the next batch. Read status messages and check expected data in the
   teaching software. Never send Escape as a generic cleanup step.

```sh
uv run scripts/win_gui_helper.py list-windows --output _qa/windows.json
uv run scripts/win_gui_helper.py guard-window --title-contains "ArcMap" --output _qa/target.json
uv run scripts/win_gui_helper.py inspect-controls --hwnd 0x12345 --output _qa/controls.json
uv run scripts/win_gui_helper.py click-control --hwnd 0x45678 --method bm_click --output _qa/click.json
uv run scripts/win_gui_helper.py type-text --hwnd 0x12345 --text "Henan_Boundary.shp" --output _qa/paste.json
```

The handles are examples. Replace them with the values returned from your
desktop. The `--hwnd` on paste verifies the recipient process, so still check
that the intended field has focus.

## Full-window capture

Keep the main window maximized with the owned dialog visible. Capture all
visible toolbars and panes. Use `--require-foreground` and inspect the saved
frame for overlays or exposed paths. Capture uses per-monitor DPI awareness
and excludes the invisible Windows frame border.

```sh
uv run scripts/annotate_shot.py capture --hwnd 0x12345 --require-foreground --raw-output screenshots/raw/S01.png --output screenshots/annotated/S01.png --box 1 180 135 430 180 --manifest-entry _qa/S01.json
```

Box edges are inclusive, relative to the raw image's top-left corner. The
default stroke is 5 px in `#E52521`. Badges sit to the left where possible,
then try another clear edge. `--screen` captures the full virtual desktop
and has no application PID guard. Use an app selector for teaching frames.

## Boundary for native scripting

Complete selection, clipping, classification, analysis, and other student
data operations in the teaching software's live workflow. Only after that
processing, use `arcpy.mapping`, PyQGIS layout APIs, or Office COM for
cartographic and layout polish such as legend sizing, inset alignment,
label positioning, or panel placement. Verify the polished layout in the
app. PowerPoint COM rendering is a separate QA operation on the finished deck.

UI glossary: window handle (窗口句柄), foreground window (前台窗口),
control bounds (控件边界), owned dialog (从属于主窗口的对话框).
