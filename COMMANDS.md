# Commands

Open the standalone HTML applet directly:

```powershell
Start-Process ".\competence-standards-tool.html"
```

Open the Oxford-branded regenerated applet:

```powershell
Start-Process ".\competence-standards-tool-oxford-branded.html"
```

Optional local preview server:

```powershell
python -m http.server 8010 --bind 127.0.0.1
```

Then open:

```text
http://127.0.0.1:8010/competence-standards-tool.html
```

For the Oxford-branded version:

```text
http://127.0.0.1:8010/competence-standards-tool-oxford-branded.html
```
