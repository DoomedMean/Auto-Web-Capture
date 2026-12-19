# Changelog

## v1.1

- Build a Windows executable with bundled Python libraries and Playwright driver; distribute `default.css` alongside it.
- Document the external browser, Word and potential Microsoft Visual C++ runtime requirements.
- Add a button to open the project folder for the current Word title.
- Preserve spaces in remarks and use the default remark for whitespace-only lines.
- Rename the default stylesheet to `default.css` and look for it beside the application.
- Support `(RRN)` and `(#RRN)` in per-endpoint remarks and show an example in the remarks field.
- Prefer Chrome for captures, falling back to Edge if Chrome cannot start.
- Add per-endpoint remarks with retrieval-reference defaults and preserve blank-line alignment.
- Clarify image dimension labels and adjust SOAP styling to reduce unnecessary line wrapping.
- Show the application version and add a safe Stop button during capture and injection.
- Automatically split tall screenshots using the configured dimensions, and add top spacing for images in Word.
- Match SOAP colors, line spacing and gutter to the reference.
- Widen MWUI fields and give SOAP content the full capture width.
- Add configurable maximum image width and height; dimensions no longer depend on the Word table.
- Restore the capture/injection loading indicator and enable CSS controls only when custom CSS is selected.
- Split tall captures at row boundaries where possible.
- Crop SOAP screenshots to their content width for improved readability.
- Add a scrollable window and a readable MWUI stylesheet for captures.
- Stop SOAP screenshots before the `LOG` line when present.

- Number selected Word cases consecutively from the first case, including existing tables.
- Provide a scrollable window for accessing controls when details are shown.
- Add an option to disable website CSS before applying optional custom CSS.
- Show an animated loading indicator while capture and Word injection run.
- Hide the manual-login control while keeping its configuration available.

- Add a Clear cache button to reset settings, endpoints and case titles while keeping the application payload.
- Add a Show/Hide details button for the capture log, hidden by default.
- Allow an optional local CSS file to style pages before capture.
- Make table-of-contents updates optional and disabled by default.
- Remember details visibility, CSS path and both options in the configuration.
- Add an original application icon to the window and Windows executable.
