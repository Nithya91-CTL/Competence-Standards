# Competence Standards Builder

Prototype tool for academics to draft competence standards from course or programme information.

## Standalone HTML applet

Open the standalone applet directly:

```powershell
Start-Process ".\competence-standards-tool.html"
```

Or open this file in a browser:

```text
C:\Users\otss0833\Work Folders\Documents\Competence Standards 2\Competence-Standards\competence-standards-tool.html
```

The standalone applet runs fully in the browser and can download Version 1 and Version 2 as `.docx` files.

## Oxford-branded regenerated applet

Open the regenerated file with title-bar branding matched to the prototype screenshot:

```powershell
Start-Process ".\competence-standards-tool-oxford-branded.html"
```

## Optional Python prototype

The earlier Python prototype is still available:

```powershell
python app.py 8000
```

Then open `http://127.0.0.1:8000`.

The prototype uses a small Python standard-library web server and `python-docx` for Word downloads. It embeds the reference framing from the June 2026 competence standards note, including descriptors, justification prompts and resources.
