# Auto Web Capture

Auto Web Capture opens a log page or saved HTML file, captures configured regions from its log entries, and inserts the screenshots into a Word test-results template. It creates a separate case folder and output document for each run.

## Requirements

- Windows
- Python 3.9 or later
- Microsoft Word desktop app (used to refresh the generated document's table of contents)
- Microsoft Edge or Google Chrome, or a Playwright-managed Chromium browser

Install the Python packages from the project directory:

```powershell
python -m pip install -r requirements.txt
```

The app tries installed Edge and Chrome first. If neither is available, install Playwright's Chromium browser:

```powershell
python -m playwright install chromium
```

## Prepare the input files

Keep the Word template in the project directory. The supplied `config.json` uses ` ` as its template name; the `.docx` extension is optional in the setting.

### Configure `config.json`

- `template`: Word template filename, relative to the project directory.
- `title`: title used in the generated document and output folder.
- `page`: page number containing the first case table to fill.
- `image_width_cm`: width of each inserted screenshot in centimeters.
- `manual_login`: set to `true` to open a visible browser and pause for login; set to `false` for headless capture.
- `skip_sources`: list of source-name fragments to skip, such as `FDS`.

The GUI saves changes back to `config.json`.

### Configure `endpoints.txt`

Add one source per line, in the order to process them. A source can be a page URL or a path to a saved HTML file. Blank lines are ignored.

Each source is assigned to a case table starting at the configured `page`, proceeding through the following cases in document order. Ensure the template has enough case tables; the app can copy additional case tables when needed.

## Run the app

From the project directory, start the graphical interface:

```powershell
python main.py
```

The GUI lets you edit the template, title, page, screenshot width, endpoints, and manual-login setting before clicking **Capture & Inject into Word**.

To run without the GUI, edit `config.json` and `endpoints.txt`, then use:

```powershell
python main.py --cli
```

When `manual_login` is enabled in CLI mode, log in or navigate in the opened browser, then press Enter in the terminal to continue.

## Output

For a title such as `<title>`, output is written under:

```text
Project/<title>/
```

The output includes the generated Word document, screenshots grouped by test case, a copy of the endpoints list, a run log, and `result.txt` with each endpoint's status. The app also writes `log.log` and `result.txt` in the project directory while running.

## Screenshot handlers

The `handlers/` package selects capture regions based on an entry's position, its `Type`, or the presence of a `Raw` field. Each handler module defines the labels that mark screenshot boundaries. To add a message type, create a handler module following the examples in that folder; the registry loads handler modules automatically.

## Git ignore file

`.gitignore` excludes generated output (`Project/`, logs, and result files), Python bytecode and virtual environments, common tool caches, and Windows/Word temporary files. It does not ignore `config.json`, `endpoints.txt`, or the Word template, since they are inputs the app needs. Review those files before committing if they contain private endpoints or other environment-specific information.
