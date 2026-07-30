# AGENTS.md

## Cursor Cloud specific instructions

This repo is a single Python toolchain that generates a PowerPoint/PDF Iceland
travel deck. There is no server/app to keep running — you run scripts to
(re)build the deck in `output/`. See `README.md` for the authoritative command
reference.

### Environment

- Python dependencies live in a repo-local virtualenv at `venv/` (git-ignored).
  The startup update script (re)creates it and installs
  `python-pptx Pillow requests staticmap`. Activate it with
  `source venv/bin/activate` before running any script.
- System packages `libreoffice-impress` (PDF export) and `poppler-utils`
  (`pdftoppm`, used to render slides to PNG for review) are baked into the VM
  snapshot, not the update script. If they are ever missing, reinstall with
  `sudo apt-get install -y libreoffice-impress poppler-utils`.

### Build / run

Standard commands are in `README.md` ("How to rebuild the presentation").
Fast path when you only changed slide content/data (not photos or maps):

```bash
source venv/bin/activate
python3 scripts/build_presentation.py        # writes output/*.pptx (35 slides)
libreoffice --headless --convert-to pdf --outdir output \
    output/Tom_and_Pam_Iceland_Adventure_2026.pptx
python3 scripts/write_credits_txt.py         # writes output/image_credits.txt
python3 scripts/validate_presentation.py     # writes output/validation_report.txt
```

### Gotchas

- `scripts/extract_images.py` and `scripts/generate_maps.py` hit the live
  Wikimedia Commons API and OSRM demo server. You do NOT need to run them
  normally — the source photos (`assets/sourced_photos/`) and maps
  (`assets/maps/`) are committed. Only re-run these if you intentionally change
  photos/maps, and expect them to require network access.
- The files in `output/` are committed but fully regenerable. Rebuilding them
  produces a git diff; leave `output/` unstaged unless a change to the deck is
  actually intended.
- `libreoffice --headless` prints `Warning: failed to launch javaldx - java may
  not function correctly`; this is harmless — the PDF still exports.
- There are no automated unit tests and no linter configured;
  `scripts/validate_presentation.py` is the QA/validation step for the deck.
