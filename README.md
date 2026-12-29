# Auto Web Capture

Auto Web Capture opens a log page or saved HTML file, captures configured regions from its log entries, and inserts the screenshots into a Word test-results template. It creates a separate case folder and output document for each run.

## Requirements

- Windows 10 or 11 (64-bit)
- Microsoft Word desktop app
- Microsoft Edge or Google Chrome
- A writable application folder and a Word template

### Windows distribution

After building the current source, copy `build\AutoWebCapture.exe` and `build\default.css` into the same writable folder on the target Windows PC and run the executable. The executable includes Python, the application libraries, and the Playwright driver; Python and its packages do not need to be installed separately. The executable does not include a browser or Microsoft Word: Word desktop and either Chrome or Edge must be installed and able to start.

The first launch extracts application files into the user's local cache; later launches reuse them. The GUI opens while it checks Word and the browser, and capture becomes available once the checks finish. If Word or both browsers cannot start, the app writes the error to `log.log` and closes when OK is clicked.

The GUI starts with built-in defaults; no existing configuration files need to be distributed. It saves `config.json`, `endpoints.txt`, `cases.txt`, and `remarks.txt` in `%LOCALAPPDATA%\AutoWebCapture` as settings and lists are saved. The default CSS path points to `default.css` beside the executable. The details visibility, CSS path and checkboxes are saved when changed; other settings and lists are saved when a capture is started. Select a Word template / Source in the GUI. Output and logs are created next to the executable, so put it in a writable folder (for example, under Documents, not Program Files). Relative HTML paths are resolved relative to the executable. A console can run `AutoWebCapture.exe --cli` after the settings and endpoints have been saved.

The build warns that Windows runtime DLLs could not be bundled. If the application reports a missing Visual C++ runtime DLL such as `VCRUNTIME140.dll`, install the latest [Microsoft Visual C++ v14 Redistributable for x64](https://aka.ms/vc14/vc_redist.x64.exe) from [Microsoft's official instructions](https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist). It is not included in the distribution.

### Build the Windows distribution

On a Windows x64 build machine with Python and internet access, install the build requirements:

```powershell
python -m pip install -r requirements-build.txt
```

Build the application:

```powershell
powershell -ExecutionPolicy Bypass -File .\build-windows.ps1
```

Distribute `build\AutoWebCapture.exe` and `build\default.css`, plus `build\enhance-website.css` if needed, not the source tree or other build files. A successful build replaces the previous executable and copies both CSS files beside it if absent; existing CSS files are not overwritten. If compilation fails, the previous executable remains intact.

### Running from source

Running from source also requires Python 3.9 or later and Microsoft Edge or Google Chrome.

Install the Python packages from the project directory:

```powershell
python -m pip install -r requirements.txt
```

The app uses Playwright to capture pages in installed Chrome first, then Edge if Chrome cannot start.

## Prepare the input files when running from source

Keep the Word template in the project directory. Set the template name in `config.json` or select it in the GUI;

### Configure `config.json`

- `template`: Word template / Source filename, relative to the project directory.
- `title`: title used in the generated document and output folder.
- `page`: displayed Word page number containing the first case table to fill.
- `image_width_cm`: width of each inserted screenshot in centimeters (GUI: **Width Image**); defaults to 15.
- `image_height_cm`: maximum height of each image part in centimeters (GUI: **Height Image**); defaults to 18.
- `manual_login`: set to `true` to open a visible browser and pause for login; set to `false` for headless capture. This setting is currently hidden in the GUI and remains available through the configuration.
- `skip_sources`: list of source-name fragments to skip, such as `FDS`.
- `show_details`: show the log textbox in the GUI; defaults to `false`.
- `custom_css_path`: path to a UTF-8 `.css` file; defaults to `default.css` beside the application. Relative paths resolve from the application directory.
- `use_custom_css`: append that CSS as a `<style>` at the end of the page's `<body>` before capturing; defaults to `false`. Normal CSS priority and specificity still apply.
- `disable_website_css`: remove the loaded page's stylesheets and inline styles before capture; defaults to `false`. If custom CSS is enabled, it is applied afterward.
- `disable_magic_css_on_html`: remove the Magic CSS editor UI and styles marked as injected by Magic CSS from `.html`/`.htm` sources before capture; defaults to `false`. This changes the browser page only, not the original HTML file. Other website styles remain unless **Disable website CSS** is enabled. Custom CSS is applied afterward.
- `update_toc`: update Word's table of contents after capture; defaults to `false`.

When running from source, the GUI saves changes back to `config.json`.

### Configure `endpoints.txt`

Add one source per line, in the order to process them. A source can be a page URL or a path to a saved HTML file. Blank lines are ignored.

Each source is assigned to a case table starting at the configured `page`, proceeding through the following cases in document order. The app uses Microsoft Word to repaginate a read-only copy of the template and resolve Word's automatic page number, including pages added by long screenshots; manually typed footer text is not used. If a case starts on that page, it is selected before a case continuing from an earlier page; otherwise, the continuing case is selected. If multiple cases match or a page number is repeated in different sections, the app stops instead of guessing. The run log records the selected case; verify it before relying on the output. Page layout can differ between computers, so check the page number in Word on the computer running the app. Existing configurations that relied on the old manual-page-break count may need a different page number.

The app copies additional case tables when needed.

### Configure `cases.txt`

Add one case title per line, in the same order as the endpoints. Each title replaces the title of the corresponding existing or newly copied case table. Blank lines leave that case title empty; missing titles are also empty. The first selected case keeps its number; subsequent selected cases increment its final component (for example, `3.1` becomes `3.2`), including when reusing existing tables. Other case tables are unchanged.

### Configure `remarks.txt`

Add one remark per endpoint, in the same order as the endpoints. Each remark replaces the entire expected-result paragraph containing `reff: xxx`. Use `(RRN)` or `(#RRN)` in a remark to insert that endpoint's `retrievalReferenceNumber`, for example `Transaksi tidak berhasil reff: (RRN) (rekening pasif)`. Tokens are case-insensitive; other text such as `(rrn abc)` is left unchanged. Spaces in remarks are preserved. Blank or whitespace-only or missing lines use `Transaksi dengan reff: <retrievalReferenceNumber>`. If the number is unavailable, the placeholder or default uses `RRN NOT FOUND`. Other paragraphs in the cell are retained. The app logs a warning if the expected-result row has no reference placeholder.

For a BDS page whose first captured entry is `dsp-abcs-request`, the app uses the first non-empty `dspRetrievalReferenceNumber` from a `dsp-abcs-response` if the first entry has no `retrievalReferenceNumber`. Other pages continue to use the first captured entry's `retrievalReferenceNumber`.

## Run the app

From the project directory, start the graphical interface:

```powershell
python main.py
```

The GUI displays the application version and lets you edit the template, title, page, Width Image, Height Image, endpoints, case titles and remarks before clicking **Capture & Inject into Word**. Image dimensions are saved when their fields lose focus; the lists are saved when capture starts. Use **Show details** to reveal the log. Optionally select a `.css` file and enable **Use custom CSS**, enable **Disable website CSS**, enable **Disable Magic CSS from HTML**, or enable **Update table of contents**. These options are off by default. A loading indicator is shown while capture and Word injection are running.

Use **Open project folder** to open the existing output folder for the current Word title. If the title is empty or the folder does not exist yet, the app displays a message.

For readable MWUI screenshots, enable **Use custom CSS** with the default `default.css` beside the application, and enable **Disable website CSS**. You can also browse to a different stylesheet. The CSS path and Browse button are disabled when custom CSS is off. The GUI has a vertical scrollbar for reaching controls when the window is small or the log is visible. Raw captures automatically start at `SOAP` or `XMLNSC` and stop before the `LOG` line when present; otherwise they continue to the end of `Raw`.

To retain the website's colors and general layout while enlarging log text, select `enhance-website.css` with **Use custom CSS** enabled and **Disable website CSS** off. For saved HTML that contains Magic CSS, enable **Disable Magic CSS from HTML** as needed. Long fields and raw lines may wrap to remain visible, and the larger text may produce more screenshot parts. Copy this CSS file to the target PC when using the Windows distribution.

Each screenshot is inserted at Width Image with its aspect ratio preserved. Tall captures are automatically split into ordered images at Height Image, preferably between rows. Images in Word include a small transparent top gap, including on continuation pages. The app does not measure the Word table or page: choose dimensions that fit the template, including any repeated headers and spacing. Images may overflow the page or table if the configured dimensions are too large. SOAP screenshots use the full content width rather than including an empty label column.

The absence of a separately installed Python interpreter does not itself reduce image quality. Differences between PCs can still result from browser versions, installed fonts, CSS settings, image dimensions, Word zoom and Word's image-compression settings. Use the same stylesheet and dimensions on both PCs; in Word, **File > Options > Advanced > Image Size and Quality > Do not compress images in file** can prevent recompression when editing and saving.

**Stop** is enabled during capture and injection. After confirmation, the app stops at the next safe point, closes its browser, and leaves the previous output document unchanged. A browser navigation, Word pagination, or Word TOC update already in progress must finish before the stop completes. Screenshots and logs from the interrupted run may be incomplete.

**Clear cache** resets the configuration to defaults and empties the endpoint, case and remark lists after confirmation. It does not remove the extracted application payload, generated documents, screenshots, or run logs. When running from source, this resets the input files in the project directory.

To run without the GUI, edit `config.json`, `endpoints.txt`, `cases.txt`, and optionally `remarks.txt`, then use:

```powershell
python main.py --cli
```

CLI startup creates empty `endpoints.txt`, `cases.txt`, and `remarks.txt` files if they do not exist; existing files are not changed. At least one endpoint is required to capture.

When `manual_login` is enabled in CLI mode, log in or navigate in the opened browser, then press Enter in the terminal to continue.

## Output

For a title such as `<title>`, output is written under:

```text
Project/<title>/
```

The output includes the generated Word document, screenshots grouped by test case, copies of the endpoints, case title and remark lists when present, a run log, and `result.txt` with each endpoint's status. The app also writes `log.log` and `result.txt` next to the executable (or in the project directory when running from source).

## Screenshot handlers

The `handlers/` package selects capture regions based on an entry's position, its `Type`, or the presence of a `Raw` field. `other.py` handles the first entry unless it is a DSP request, as well as entries without a more specific handler. Its captures run from `Id` to `!code`, or to the end of the entry if `!code` is missing. Each handler module defines the labels that mark screenshot boundaries. To add a message type, create a handler module following the examples in that folder; the registry loads handler modules automatically. Rebuild the Windows distribution after changing handlers.

## Source structure

`main.py` starts the GUI or CLI. The `app/` package contains startup checks, settings, screenshot capture, Word processing, the capture pipeline, stop control, and the GUI in separate modules. Paths for settings, output, and bundled resources remain relative to the application, not the package.

## Git ignore file

`.gitignore` excludes generated output (`Project/`, logs, and result files), Python bytecode and virtual environments, common tool caches, and Windows/Word temporary files. It does not ignore `config.json`, `endpoints.txt`, `cases.txt`, `remarks.txt`, or the Word template, since they are inputs the app needs. Review those files before committing if they contain private endpoints or other environment-specific information.