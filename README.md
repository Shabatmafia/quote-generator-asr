# Quote Generator — One-Click Windows App

## What staff see

1. Double-click the **Quote Generator** icon (Desktop or Start menu)
2. The app finds the newest JotForm export by itself (Downloads/Desktop) and shows a plain list of **customer names** — nothing else
3. Click a name → press the big **Generate Quote** button
4. **"✓ Quote Created Successfully"** appears with an **Open File** button

Quotes always go to the **`Quotes` folder on the Desktop**. There are no settings, no columns, no IDs, no file paths. If the export isn't found automatically, one big button appears instead: *Open Quote List*. Picking a wrong file just shows "Wrong file selected — please export from JotForm again." Nothing technical can ever appear; details go silently to `Desktop\Quotes\error_log.txt`.

## Getting the installer (no Python, no scripts — built in the cloud)

A free GitHub account builds everything for you:

1. Create a **private repository** at github.com
2. Upload: `app.py`, `data_loader.py`, `proposal_generator.py`, `installer.iss`, `Proposal  PERSONAL AUTO 23mar2026.pptx`, and `build-windows.yml` — the last one must be placed at the path **`.github/workflows/build-windows.yml`** (in the GitHub upload screen, type that as the file name and it creates the folders)
3. Open the **Actions** tab → **Build Windows app** → **Run workflow**
4. After ~5 minutes, download **QuoteGenerator-Setup** from the run's Artifacts

`QuoteGenerator-Setup.exe` is a normal double-click installer: staff run it once, click Install, and get a **Quote Generator** icon. Also produced: `QuoteGenerator-exe` (the bare portable .exe) if you prefer to copy a single file around instead of installing.

(Alternative: if you'd rather build locally, `build.bat` still works on any Windows PC with Python — double-click it and grab `dist\QuoteGenerator.exe`.)

## How auto-detection works

On startup the app looks in **Downloads** and **Desktop** for the newest `.xlsx` whose name looks like the JotForm export (contains "Auto_Insurance_Proposal", "Proposal_Form", or "JotForm") and validates it before using it. Unrelated spreadsheets are never opened silently. The tiny "use a different file" link at the bottom is the only manual option.

## Updating the proposal template

The template is embedded inside the exe. Two ways to update it later: re-run the cloud build with the new `.pptx` in the repo, or simply place the new `.pptx` (same filename) next to the installed `QuoteGenerator.exe` — a template beside the exe always wins.

## Project files

| File | Purpose |
|---|---|
| `app.py` | The window — auto-detect, name list, Generate Quote, success screen |
| `data_loader.py` | Reads/validates the JotForm export; finds the newest export automatically |
| `proposal_generator.py` | Fills the PowerPoint template (output formatting unchanged) |
| `build-windows.yml` | Cloud build — place at `.github/workflows/` in your repo |
| `installer.iss` | Recipe for the double-click installer (used by the cloud build) |
| `build.bat` | Optional local build alternative |
