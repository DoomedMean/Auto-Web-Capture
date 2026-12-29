# Changelog

## v1.2

- Detect BDS cases automatically and use `dspRetrievalReferenceNumber` from a DSP response when the first message has no retrieval reference number.
- Capture Raw messages in either SOAP or XMLNSC format.
- Add `enhance-website.css` to enlarge and wrap text while retaining website colors and typography.

## v1.1

- Resolve the configured starting page through Microsoft Word's repagination and displayed page numbers before selecting case tables, including ambiguity checks and support for continuing cases that span pages.
- Process a temporary copy of the Word template so the source document is not modified during page layout checks.
- Record application startup and startup failures in `startup.log`, with a Windows error dialog for GUI startup failures.
- Use **Word template / Source** terminology consistently in the interface and documentation.
- Build a Windows executable with bundled Python libraries and Playwright driver; distribute `default.css` alongside it.
- Add a button to open the project folder for the current Word title.
- Support `(RRN)` and `(#RRN)` in per-endpoint remarks and show an example in the remarks field.
- Prefer Chrome for captures, falling back to Edge if Chrome cannot start.
- Add per-endpoint remarks with retrieval-reference defaults and preserve blank-line alignment.
- Show the application version and add a safe Stop button during capture and injection.
- Automatically split tall screenshots using the configured dimensions, and add top spacing for images in Word.
- Add configurable maximum image width and height; dimensions no longer depend on the Word table.
- Stop SOAP screenshots before the `LOG` line when present.
- Number selected Word cases consecutively from the first case, including existing tables.
- Provide a scrollable window for accessing controls when details are shown.
- Add **Disable Magic CSS from HTML** to remove Magic CSS editor elements and marked styles before capture without changing the source HTML or removing other website styles.
- Arrange the capture options in two columns and label the website CSS option **Disable website CSS**.
- Append custom CSS after the loaded page's styles so it can override rules of equal priority and specificity.
- Add an option to disable website CSS before applying optional custom CSS.
- Show an animated loading indicator while capture and Word injection run.
- Hide the manual-login control while keeping its configuration available.
- Add a Clear cache button to reset settings, endpoints and case titles while keeping the application payload.
- Add a Show/Hide details button for the capture log, hidden by default.
- Allow an optional local CSS file to style pages before capture.
- Make table-of-contents updates optional and disabled by default.
- Remember details visibility, CSS path and both options in the configuration.
- Add an original application icon to the window and Windows executable.