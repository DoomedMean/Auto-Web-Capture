"""Auto Web Capture GUI and CLI entry point."""
import sys
import traceback

from app.startup import (APP_VERSION, check_browser_available, check_word_available,
                         ensure_standard_handles, log_startup, report_startup_failure)

if __name__ == "__main__":
    try:
        log_startup(f"START Auto Web Capture v{APP_VERSION}")
    except OSError as exc:
        report_startup_failure(exc)
        raise

try:
    from app.settings import ensure_cli_input_files
    from app.pipeline import make_tee, run_pipeline
    from app.gui import run_gui
except Exception as exc:
    if __name__ == "__main__":
        report_startup_failure(exc)
    raise

if __name__ == "__main__":
    try:
        ensure_standard_handles()
        if "--cli" in sys.argv:
            try:
                ensure_cli_input_files()
                try:
                    check_word_available()
                    check_browser_available()
                except RuntimeError as exc:
                    make_tee()(f"FAILED: {exc}")
                    raise
                log_startup("READY: Microsoft Word and browser checks passed")
            except Exception as exc:
                log_startup(f"FAILED: {exc}\n{traceback.format_exc()}")
                sys.exit(f"ERROR: {exc}")
            try:
                run_pipeline(ask_login=lambda: input("Log in in the browser, then press Enter here... "))
            except Exception as exc:   # already written to the log file by run_pipeline
                sys.exit(f"ERROR: {exc}")   # friendly message instead of a traceback
        else:
            run_gui()
    except Exception as exc:
        report_startup_failure(exc)
        raise
