RollPrint 1.0 - roll layout and poster printing for the HP DesignJet T520
================================================================

MAKING RollPrint.exe (optional, once)
Double-click "Build RollPrint exe.bat" on a Windows PC with Python installed.
It creates RollPrint.exe in this folder. Copy that one file to any Windows
PC and double-click it - those PCs don't need Python or anything else.

SETUP WITHOUT THE EXE
1. Install Python from https://www.python.org/downloads/
   (on the first install screen, tick "Add python.exe to PATH").
2. Install the full HP DesignJet T520 printer driver from HP's support site
   if it isn't installed already.
3. Double-click Install.bat.

EVERYDAY USE
1. Open RollPrint.exe (or "Start RollPrint.bat").
2. Step 1: drag PDFs or pictures onto step 1, or click the box to choose.
   Each file shows as a picture tile. Click a tile (Ctrl-click for several),
   then pick its size (Original, A4-A0, Roll width) and shape underneath.
   Use - / + on a tile for copies, the cross to remove it, and Aa Text...
   (or double-click) to add a title and date line.
3. Step 2: pick the roll in the printer and switch the layout options on or
   off. "Logo and footer..." adds your logo and a footer line to every print.
   "More settings..." has edges, gaps, borders, size and print quality.
   Save settings you use often with "Save".
4. Check the preview (zoom with - Fit +), then press Print in step 3,
   or Save PDF to keep a copy.
The Light / Dark button in the top corner switches the colours.

FEATURES
- Roll or sheet paper (A4, A3, A2), posters A4-A0, roll width or banners
  wider than the roll (printed in overlapping strips to join).
- Several prints side by side, turned to save paper, lined up left, centre
  or right, with cut marks, white borders or bleed.
- Poster text, logo and footer; colour, greyscale or black & white;
  Fast / Normal / Best quality.
- Warnings for blurry pictures, damaged files and missing PDF fonts;
  yellow shading for anything that would be cut off.
- Save and reopen jobs, undo/redo, paper-left tracking, test strip,
  print history, light/dark colours, bigger text, automatic updates.

PRINTER DRIVER
RollPrint prints through the HP DesignJet T520's own Windows driver, which
HP doesn't allow to be bundled. If it isn't installed, step 3 shows a
"Get the HP driver" button that opens HP's download page. Windows can also
often install it by itself: Settings > Printers & scanners > Add device.

UPDATES (GITHUB)
RollPrint can check a GitHub project for new versions and update itself.
One-off setup:
1. Create a GitHub repository (e.g. "RollPrint") and upload this folder,
   including the hidden .github folder.
2. In RollPrint: Settings > Updates..., type owner/name (e.g.
   yourname/RollPrint). This copy is already set to craigjduffy/Rollprint
   (UPDATE_REPO near the top of RollPrint.py).
Publishing a new version:
1. Change APP_VERSION in RollPrint.py (e.g. "1.0.1") and the numbers in
   version_info.txt.
2. Commit, then create a tag with the same number: v1.0.1, and push it.
3. GitHub builds RollPrint.exe and publishes it as a release. Every copy
   of RollPrint offers the update the next day (or via Help > Check for
   updates), and asks before installing.
Keep RollPrint.exe somewhere you can write to (Documents or Desktop), not
Program Files, so it can replace itself.

HELP INSIDE THE APP
- Hover over any button or setting for a short explanation.
- The "?" button on each step, the Help menu, or F1 open the full guide.
- Right-click a file for quick options; double-click it to add text.
- Shortcuts: Ctrl+O add files, Ctrl+T text, Ctrl+S save job, Ctrl+E save PDF, Ctrl+P print,
  Delete removes the selected files.

NOTES
- Pictures use their own resolution (dpi) to work out print size; pictures
  with no resolution are treated as 300 dpi. Change "Print size (%)" to adjust.
- If Print says the driver changed the paper length, use "Save as PDF" and
  print that PDF from Acrobat with the HP driver instead.
- If the app doesn't open, run "py RollPrint.py" in a Command Prompt in this
  folder to see the error message.
