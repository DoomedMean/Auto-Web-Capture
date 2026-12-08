# Auto Web Capture

Auto Web Capture opens a log page or saved HTML file, captures configured regions from its log entries, and inserts the screenshots into a Word test-results template. It creates a separate case folder and output document for each run.

## Requirements

- Windows 10 or 11 (64-bit)
- Microsoft Word desktop app
- Microsoft Edge or Google Chrome
- A writable application folder and a Word template

### Windows distribution

Copy `build\AutoWebCapture.exe` to the target Windows PC and run it. Python and Python libraries are not required. Word desktop and either Edge or Chrome must be installed and able to start. The executable does not include a browser. The first launch extracts application files into the user's local cache; later launches reuse them. The GUI opens while it checks Word and the browser, and capture becomes available once the checks finish. If Word or both browsers cannot start, the app writes the error to `log.log` and closes when OK is clicked.

The GUI starts with built-in defaults; no configuration files need to be distributed. Settings, cache, endpoints, and case titles entered through the GUI are saved in `%LOCALAPPDATA%\AutoWebCapture` when a capture is started. Select a Word template in the GUI. Output and logs are created next to the executable, so put it in a writable folder (for example, under Documents, not Program Files). Relative HTML paths are resolved relative to the executable. A console can run `AutoWebCapture.exe --cli` after the settings and endpoints have been saved.

### Build the Windows distribution

On a Windows x64 build machine with Python and internet access:
If requirements not installed yet, then run command

```powershell
python -m pip install -r requirements-build.txt
```

Build App using:

```powershell
powershell -ExecutionPolicy Bypass -File .\build-windows.ps1
```

Distribute only `build\AutoWebCapture.exe`, not the source tree or other build files. A successful build replaces the previous executable; if compilation fails, it remains intact.

### Running from source

Running from source also requires Python 3.9 or later and Microsoft Edge or Google Chrome.

Install the Python packages from the project directory:

```powershell
python -m pip install -r requirements.txt
```

The app tries installed Edge first, then Chrome.

## Prepare the input files when running from source

Keep the Word template in the project directory. Set the template name in `config.json` or select it in the GUI;

### Configure `config.json`

- `template`: Word template filename, relative to the project directory.
- `title`: title used in the generated document and output folder.
- `page`: page number containing the first case table to fill.
- `image_width_cm`: width of each inserted screenshot in centimeters.
- `manual_login`: set to `true` to open a visible browser and pause for login; set to `false` for headless capture.
- `skip_sources`: list of source-name fragments to skip, such as `FDS`.

When running from source, the GUI saves changes back to `config.json`.

### Configure `endpoints.txt`

Add one source per line, in the order to process them. A source can be a page URL or a path to a saved HTML file. Blank lines are ignored.

Each source is assigned to a case table starting at the configured `page`, proceeding through the following cases in document order. The app copies additional case tables when needed.

### Configure `cases.txt`

Add one case title per line, in the same order as the endpoints. Each title replaces the title of the corresponding existing or newly copied case table. Blank lines leave that case title empty; missing titles are also empty. Case numbers are preserved in existing tables; new tables increment the last component of the preceding number (for example, `1.1.1` becomes `1.1.2`).

## Run the app

From the project directory, start the graphical interface:

```powershell
python main.py
```

The GUI lets you edit the template, title, page, screenshot width, endpoints, case titles, and manual-login setting before clicking **Capture & Inject into Word**.

To run without the GUI, edit `config.json`, `endpoints.txt`, and `cases.txt`, then use:

```powershell
python main.py --cli
```

CLI startup creates empty `endpoints.txt` and `cases.txt` files if they do not exist; existing files are not changed. At least one endpoint is required to capture.

When `manual_login` is enabled in CLI mode, log in or navigate in the opened browser, then press Enter in the terminal to continue.

## Output

For a title such as `<title>`, output is written under:

```text
Project/<title>/
```

The output includes the generated Word document, screenshots grouped by test case, copies of the endpoints and case title lists when present, a run log, and `result.txt` with each endpoint's status. The app also writes `log.log` and `result.txt` next to the executable (or in the project directory when running from source).

## Screenshot handlers

The `handlers/` package selects capture regions based on an entry's position, its `Type`, or the presence of a `Raw` field. Each handler module defines the labels that mark screenshot boundaries. To add a message type, create a handler module following the examples in that folder; the registry loads handler modules automatically. Rebuild the Windows distribution after changing handlers.

## Git ignore file

`.gitignore` excludes generated output (`Project/`, logs, and result files), Python bytecode and virtual environments, common tool caches, and Windows/Word temporary files. It does not ignore `config.json`, `endpoints.txt`, `cases.txt`, or the Word template, since they are inputs the app needs. Review those files before committing if they contain private endpoints or other environment-specific information.