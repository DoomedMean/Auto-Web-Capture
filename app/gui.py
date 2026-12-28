import os
import threading
import traceback
from copy import deepcopy
from pathlib import Path
from queue import Empty, Queue

from .pipeline import make_tee, run_pipeline
from .settings import (DEFAULT_CONFIG, clear_app_settings, image_dimension, load_case_titles,
                       load_config, load_endpoints, load_remarks, safe_name, save_case_titles,
                       save_config, save_endpoints, save_remarks)
from .startup import (APP_DIR, APP_VERSION, check_browser_available, check_word_available,
                      log_startup)
from .stop import StopController, StopRequested


def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, font, messagebox

    root = tk.Tk()
    root.withdraw()
    try:
        cfg = load_config()
    except Exception as exc:   # broken config.json: log it and tell the user
        log_startup(f"FAILED: {exc}\n{traceback.format_exc()}")
        make_tee()(f"FAILED: {exc}\n{traceback.format_exc()}")
        messagebox.showerror("Error", str(exc), parent=root)
        root.destroy()
        return
    root.title(f"Auto Web Capture v{APP_VERSION}")
    root.iconbitmap(str(Path(__file__).resolve().parent.parent / "app.ico"))
    width, height = 800, 460
    x = max((root.winfo_screenwidth() - width) // 2, 0)
    y = max((root.winfo_screenheight() - height) // 2, 0)
    root.geometry(f"{width}x{height}+{x}+{y}")
    root.deiconify()

    canvas = tk.Canvas(root, highlightthickness=0)
    scrollbar = ttk.Scrollbar(root, orient="vertical", command=canvas.yview)
    scrollbar.pack(side="right", fill="y")
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(side="left", fill="both", expand=True)
    content = ttk.Frame(canvas)
    content_window = canvas.create_window((0, 0), window=content, anchor="nw")
    content.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda event: canvas.itemconfigure(content_window, width=event.width))

    def scroll_form(event):
        if event.widget.winfo_class() not in ("Text", "Scrollbar", "TScrollbar") and event.delta:
            steps = int(event.delta / 120) or (1 if event.delta > 0 else -1)
            canvas.yview_scroll(-steps, "units")
            return "break"

    root.bind_all("<MouseWheel>", scroll_form)

    # ---- settings fields -------------------------------------------------
    form = ttk.Frame(content, padding=8)
    form.pack(fill="x")
    vars_ = {
        "template": tk.StringVar(value=cfg["template"]),
        "title": tk.StringVar(value=cfg["title"]),
        "page": tk.StringVar(value=str(cfg["page"])),
        "image_width_cm": tk.StringVar(value=str(cfg["image_width_cm"])),
        "image_height_cm": tk.StringVar(value=str(cfg["image_height_cm"])),
        "manual_login": tk.BooleanVar(value=cfg["manual_login"]),
        "custom_css_path": tk.StringVar(value=cfg["custom_css_path"]),
        "update_toc": tk.BooleanVar(value=cfg["update_toc"]),
        "use_custom_css": tk.BooleanVar(value=cfg["use_custom_css"]),
        "show_details": tk.BooleanVar(value=cfg["show_details"]),
        "disable_website_css": tk.BooleanVar(value=cfg["disable_website_css"]),
        "disable_magic_css_on_html": tk.BooleanVar(value=cfg["disable_magic_css_on_html"]),
    }
    rows = [("Word template / Source", "template", True),
            ("Word title", "title", False), ("Word page number (1st endpoint)", "page", False),
            ("Width Image (cm)", "image_width_cm", False),
            ("Height Image (cm)", "image_height_cm", False)]
    for r, (label, key, browse) in enumerate(rows):
        ttk.Label(form, text=label).grid(row=r, column=0, sticky="w", pady=2)
        entry = ttk.Entry(form, textvariable=vars_[key], width=80)
        entry.grid(row=r, column=1, sticky="we", padx=4)
        if key in ("image_width_cm", "image_height_cm"):
            entry.bind("<FocusOut>", lambda event, k=key, name=label: persist_dimension(k, name))
        if browse:
            ttk.Button(form, text="Browse", command=lambda k=key: vars_[k].set(
                filedialog.askopenfilename(parent=root, filetypes=[("Word documents", "*.docx")])
                or vars_[k].get())).grid(row=r, column=2)
    def persist_preferences():
        cfg.update({key: vars_[key].get() for key in
                    ("custom_css_path", "update_toc", "use_custom_css", "show_details",
                     "disable_website_css", "disable_magic_css_on_html")})
        try:
            save_config(cfg)
        except OSError as exc:
            messagebox.showerror("Error", f"Could not save settings: {exc}", parent=root)

    def persist_dimension(key, label):
        try:
            value = image_dimension(vars_[key].get(), label)
            save_config({**cfg, key: value})
        except (ValueError, OSError) as exc:
            messagebox.showerror("Error", str(exc), parent=root)
        else:
            cfg[key] = value

    def browse_css():
        path = filedialog.askopenfilename(parent=root, filetypes=[("CSS files", "*.css")])
        if path:
            vars_["custom_css_path"].set(path)
            persist_preferences()

    css_row = len(rows)
    ttk.Label(form, text="Custom CSS").grid(row=css_row, column=0, sticky="w", pady=2)
    css_entry = ttk.Entry(form, textvariable=vars_["custom_css_path"], width=80)
    css_entry.grid(row=css_row, column=1, sticky="we", padx=4)
    css_entry.bind("<FocusOut>", lambda event: persist_preferences())
    css_browse = ttk.Button(form, text="Browse", command=browse_css)
    css_browse.grid(row=css_row, column=2)

    def update_css_controls():
        state = ["!disabled"] if vars_["use_custom_css"].get() else ["disabled"]
        css_entry.state(state)
        css_browse.state(state)

    def on_css_toggle():
        update_css_controls()
        persist_preferences()

    update_css_controls()
    # endpoints: one per line, in order (1st -> start page, 2nd -> next page, ...)
    ttk.Label(form, text="Endpoints (one per line)").grid(row=css_row + 1, column=0, sticky="nw", pady=2)
    ep_box = tk.Text(form, height=4, width=80)
    ep_box.grid(row=css_row + 1, column=1, sticky="we", padx=4)
    ep_box.insert("1.0", "\n".join(load_endpoints()))
    ttk.Label(form, text="Case titles (one per endpoint)").grid(row=css_row + 2, column=0, sticky="nw", pady=2)
    case_box = tk.Text(form, height=4, width=80)
    case_box.grid(row=css_row + 2, column=1, sticky="we", padx=4)
    case_box.insert("1.0", "\n".join(load_case_titles()))
    ttk.Label(form, text="Remarks (one per endpoint)").grid(row=css_row + 3, column=0, sticky="nw", pady=2)
    remarks_box = tk.Text(form, height=4, width=80)
    remarks_box.grid(row=css_row + 3, column=1, sticky="we", padx=4)
    remarks_text = "\n".join(load_remarks())
    remarks_box.insert("1.0", remarks_text)
    remarks_box.tag_configure("placeholder", foreground="gray")
    placeholder_visible = False

    def show_remarks_placeholder(event=None):
        nonlocal placeholder_visible
        if not remarks_box.get("1.0", "end-1c"):
            remarks_box.insert("1.0", "Transaksi dengan reff: (#RRN)", "placeholder")
            placeholder_visible = True

    def hide_remarks_placeholder(event=None):
        nonlocal placeholder_visible
        if placeholder_visible:
            remarks_box.delete("1.0", "end")
            placeholder_visible = False

    remarks_box.bind("<FocusIn>", hide_remarks_placeholder)
    remarks_box.bind("<FocusOut>", show_remarks_placeholder)
    if not remarks_text:
        show_remarks_placeholder()
    # note_font = font.nametofont("TkDefaultFont", root=root).copy()
    note_font = font.nametofont("TkDefaultFont").copy()
    note_font.configure(slant="italic")
    ttk.Label(form, text="Note: use (RRN) or (#RRN) to extract retrievalReferenceNumber from image",
              font=note_font, foreground="#666666").grid(
        row=css_row + 4, column=1, sticky="w", padx=4, pady=(0, 8))
    options = ttk.Frame(form)
    options.grid(row=css_row + 5, column=1, sticky="w", padx=4)
    ttk.Checkbutton(options, text="Update table of contents",
                    variable=vars_["update_toc"], command=persist_preferences).grid(row=0, column=0, sticky="w")
    ttk.Checkbutton(options, text="Use custom CSS",
                    variable=vars_["use_custom_css"], command=on_css_toggle).grid(row=0, column=1, sticky="w", padx=(16, 0))
    ttk.Checkbutton(options, text="Disable website CSS",
                    variable=vars_["disable_website_css"], command=persist_preferences).grid(row=1, column=0, sticky="w")
    ttk.Checkbutton(options, text="Disable Magic CSS from HTML",
                    variable=vars_["disable_magic_css_on_html"], command=persist_preferences).grid(
        row=1, column=1, sticky="w", padx=(16, 0))
    form.columnconfigure(1, weight=1)

    # ---- log + run -------------------------------------------------------
    logbox = tk.Text(content, height=6)
    if vars_["show_details"].get():
        logbox.pack(fill="both", expand=True, padx=8, pady=4)

    actions = ttk.Frame(content)
    actions.pack(pady=4)

    def toggle_details():
        visible = not vars_["show_details"].get()
        vars_["show_details"].set(visible)
        if visible:
            logbox.pack(fill="both", expand=True, padx=8, pady=4, before=actions)
        else:
            logbox.pack_forget()
        details_btn.config(text="Hide details" if visible else "Show details")
        persist_preferences()

    details_btn = ttk.Button(actions, text="Hide details" if vars_["show_details"].get() else "Show details",
                             command=toggle_details)
    details_btn.pack(side="left", padx=4)

    def clear_cache():
        nonlocal placeholder_visible
        if not messagebox.askyesno(
            "Clear cache", "Reset all settings and clear the endpoint, case and remark lists? "
            "Application libraries and startup cache will be kept.", parent=root
        ):
            return
        try:
            clear_app_settings()
        except OSError as exc:
            messagebox.showerror("Error", f"Could not clear app settings: {exc}", parent=root)
            return
        cfg.clear()
        cfg.update(deepcopy(DEFAULT_CONFIG))
        for key, var in vars_.items():
            var.set(cfg[key])
        update_css_controls()
        ep_box.delete("1.0", "end")
        case_box.delete("1.0", "end")
        remarks_box.delete("1.0", "end")
        placeholder_visible = False
        show_remarks_placeholder()
        logbox.delete("1.0", "end")
        logbox.pack_forget()
        details_btn.config(text="Show details")
        messagebox.showinfo("Clear cache", "Settings, endpoints, cases and remarks have been cleared.", parent=root)

    clear_btn = ttk.Button(actions, text="Clear cache", command=clear_cache)
    clear_btn.pack(side="left", padx=4)

    def log(msg):
        # called from worker thread -> schedule on the UI thread
        root.after(0, lambda: (logbox.insert("end", msg + "\n"), logbox.see("end")))

    def ask_login():
        """Block the worker thread until the user confirms login in the browser."""
        ev = threading.Event()
        root.after(0, lambda: (messagebox.showinfo(
            "Login", "Log in / open the log page in the browser, then click OK."), ev.set()))
        ev.wait()

    def collect():
        """Read the form into a config dict and persist it."""
        c = {**cfg, **{k: v.get() for k, v in vars_.items()}}   # keep keys that are not in the form (skip_sources)
        try:
            c["page"] = int(c["page"])
        except ValueError as exc:
            raise ValueError("Page must be an number.") from exc
        c["image_width_cm"] = image_dimension(c["image_width_cm"], "Width Image")
        c["image_height_cm"] = image_dimension(c["image_height_cm"], "Height Image")
        save_config(c)
        cfg.update(c)
        eps = [l.strip() for l in ep_box.get("1.0", "end").splitlines() if l.strip()]
        save_endpoints(eps)
        titles_text = case_box.get("1.0", "end-1c")
        save_case_titles([line.strip() for line in titles_text.split("\n")] if titles_text else [])
        remarks_text = "" if placeholder_visible else remarks_box.get("1.0", "end-1c")
        save_remarks(remarks_text.split("\n") if remarks_text else [])
        return c, eps

    stop = None
    capture_running = False

    def on_run():
        nonlocal stop, capture_running
        try:
            c, eps = collect()
        except (ValueError, OSError) as exc:
            message = str(exc)
            make_tee(log)(f"FAILED: {message}")
            messagebox.showerror("Error", message)
            return
        btn.config(state="disabled")
        clear_btn.config(state="disabled")
        stop = StopController()
        capture_running = True
        stop_btn.config(state="normal")
        status.set("Capturing and injecting into Word...")
        loading.pack(side="left", padx=4)
        animate_loading()

        def work():
            try:
                run_pipeline(c, eps, log, ask_login, stop)
            except StopRequested:
                root.after(0, lambda: (
                    finish_capture(), messagebox.showinfo("Stopped", "Capture stopped safely. "
                                                        "The output document was not replaced.")))
            except Exception as exc:
                log(f"ERROR: {exc}")
                root.after(0, lambda message=str(exc): (
                    finish_capture(), messagebox.showerror("Error", message)))
            else:
                root.after(0, lambda: (
                    finish_capture(), messagebox.showinfo("Done", "Word file and screenshots created.")))
        threading.Thread(target=work, daemon=True).start()

    def on_stop():
        if not capture_running:
            return
        if not messagebox.askyesno(
            "Stop capture", "The file can be corrupt if the process is interrupted. "
            "Are you sure you want to stop?", parent=root
        ):
            return
        if capture_running and stop is not None:
            if stop.request():
                stop_btn.config(state="disabled")
                status.set("Stopping safely, please wait...")
            else:
                messagebox.showinfo("Stop capture", "The document has already been saved.", parent=root)

    def open_project_folder():
        title = vars_["title"].get().strip()
        if not title:
            messagebox.showinfo("Open project folder", "Enter a Word title first.", parent=root)
            return
        project_dir = APP_DIR / "Project" / safe_name(title)
        try:
            if not project_dir.is_dir():
                messagebox.showinfo("Open project folder", f"Project folder not found:\n{project_dir}", parent=root)
                return
            os.startfile(str(project_dir))
        except OSError as exc:
            messagebox.showerror("Open project folder", f"Could not open project folder: {exc}", parent=root)

    capture_area = ttk.Frame(content)
    capture_area.pack(pady=6)
    btn = ttk.Button(capture_area, text="Capture & Inject into Word", command=on_run, state="disabled")
    btn.pack(side="left")
    stop_btn = ttk.Button(capture_area, text="Stop", command=on_stop, state="disabled")
    stop_btn.pack(side="left", padx=4)
    ttk.Button(capture_area, text="Open project folder", command=open_project_folder).pack(side="left", padx=4)
    loading = ttk.Label(capture_area, width=2)
    loading_job = None

    status = tk.StringVar(value="Checking Microsoft Word and browser...")
    ttk.Label(content, textvariable=status).pack()

    def animate_loading(index=0):
        nonlocal loading_job
        loading.config(text="|/-\\"[index % 4])
        loading_job = root.after(150, lambda: animate_loading(index + 1))

    def finish_capture():
        nonlocal loading_job, capture_running, stop
        if loading_job is not None:
            root.after_cancel(loading_job)
            loading_job = None
        loading.pack_forget()
        status.set("Ready")
        capture_running = False
        stop = None
        btn.config(state="normal")
        clear_btn.config(state="normal")
        stop_btn.config(state="disabled")

    startup_result = Queue()

    def check_dependencies():
        for title, check in (("Microsoft Word", check_word_available), ("Browser", check_browser_available)):
            try:
                check()
            except Exception as exc:
                startup_result.put((title, str(exc), traceback.format_exc()))
                return
        startup_result.put(None)

    def finish_startup():
        try:
            result = startup_result.get_nowait()
        except Empty:
            root.after(100, finish_startup)
            return
        if result is None:
            try:
                log_startup("READY: Microsoft Word and browser checks passed")
            except OSError as exc:
                messagebox.showerror("Error", f"Could not write startup.log: {exc}", parent=root)
                root.destroy()
                return
            status.set("Ready")
            btn.config(state="normal")
            return
        title, message, details = result
        try:
            log_startup(f"FAILED: {message}\n{details}")
        except OSError as log_exc:
            message += f"\n\nCould not write startup.log: {log_exc}"
        try:
            make_tee()(f"FAILED: {message}\n{details}")
        except OSError as log_exc:
            message += f"\n\nCould not write log.log: {log_exc}"
        messagebox.showerror(title, message, parent=root)
        root.destroy()

    threading.Thread(target=check_dependencies, daemon=True).start()
    root.after(100, finish_startup)
    def close_window():
        if capture_running:
            messagebox.showinfo("Capture in progress", "Stop the capture and wait for it to finish before closing.",
                                parent=root)
            return
        persist_preferences()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", close_window)
    root.mainloop()
