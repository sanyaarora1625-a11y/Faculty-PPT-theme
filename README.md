# AE/JE Deck Studio — Faculty Retheme Dashboard

A small local web app. Faculty drop in a source PPT and get back a copy
converted into the AE/JE dashboard theme — colors, fonts, and logo — with
every question, option, table, and figure preserved exactly.

No paid API, no external service. Runs entirely on your own machine.

## Setup (one-time)

You need Python 3.9+ installed. Then, from this folder:

```bash
pip install -r requirements.txt
```

## Run it

```bash
python3 app.py
```

Open **http://localhost:5000** in a browser. Leave the terminal window open —
that's what's running the app. Press `Ctrl+C` in the terminal to stop it.

To let other people on your office network use it too, share
`http://<your-computer's-IP-address>:5000` instead of localhost.

## How faculty use it

1. Drag a `.pptx` onto the page, or click to browse for one.
2. The app reads the deck and shows how many slides it found.
3. Optionally narrow the "Start slide" / "End slide" range — otherwise the
   whole deck is converted.
4. Click **Convert to AE/JE theme** and download the result when it's ready.

## What actually changes

Only visual styling — nothing in the content:

- Background, text colors, and fonts switch to the AE/JE palette (gold
  headline / white body / gold correct-answer highlight)
- The Testbook/SuperCoaching logo is replaced with the AE/JE logo
- A red "Question"/"Answer" badge is added top-left on each slide
- Every word, number, table, and embedded image is left exactly as uploaded

See `pipeline/DESIGN_SYSTEM.md` for the full rule set and the assumptions the
detection logic relies on (e.g. that questions start with "Q." / "Ans.").

## Folder structure

```
app.py                   Flask server — upload, convert, download routes
templates/index.html     The single-page UI
pipeline/patch_theme.py  Re-fonts the whole deck via the theme XML
pipeline/transform.py    Applies colors, logo swap, and the badge per slide
pipeline/DESIGN_SYSTEM.md Design rules + how to adapt this to a new source format
assets/aeje_logo.png     The AE/JE logo used on every themed slide
uploads/, outputs/       Working folders — safe to empty any time the app is stopped
```

## Notes

- Files are processed one at a time, synchronously — for a very large deck
  (300+ slides), conversion can take up to a minute or so.
- Uploaded and generated files sit in `uploads/` and `outputs/` only
  temporarily; feel free to clear those folders when the app isn't running.
- This is a local development server, meant for internal/office use — not
  hardened for exposing directly to the public internet.
