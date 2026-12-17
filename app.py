"""Damac Bay 2 - Weekly KPI Updater (portable Windows app).

GUI:  double-click the .exe
CLI:  DB2-KPI-Updater.exe --xer file.xer --prev "C:\\...\\07 Dec 2026" --out "C:\\...\\14 Dec 2026" [--date 2026-12-14]
"""
import json, os, sys, threading, traceback, datetime as dt

from db2kpi import engine, __version__

SETTINGS = os.path.join(os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__)),
                        "DB2-KPI-Updater.settings.json")


def load_settings():
    try:
        return json.load(open(SETTINGS, encoding="utf8"))
    except Exception:
        return {}


def save_settings(d):
    try:
        json.dump(d, open(SETTINGS, "w", encoding="utf8"), indent=1)
    except Exception:
        pass


def cli(argv):
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--xer", required=True)
    ap.add_argument("--prev", required=True, help="folder or .zip with last week's KPI files")
    ap.add_argument("--out", required=True)
    ap.add_argument("--date", help="report date YYYY-MM-DD (default: Monday of the P6 data date)")
    a = ap.parse_args(argv)
    d = dt.datetime.strptime(a.date, "%Y-%m-%d") if a.date else None
    outs, log = engine.run(a.xer, a.prev, a.out, d, progress=print)
    for o in outs:
        print(o)
    for s, m in log.warnings:
        print("WARNING [%s] %s" % (s, m))


def gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    st = load_settings()
    root = tk.Tk()
    root.title("Damac Bay 2 - Weekly KPI Updater  v%s" % __version__)
    root.geometry("780x560")
    root.minsize(700, 480)
    pad = dict(padx=10, pady=4)
    v_xer, v_prev, v_out, v_date = (tk.StringVar(value=st.get("xer", "")), tk.StringVar(value=st.get("prev", "")),
                                    tk.StringVar(value=""), tk.StringVar(value=""))

    frm = ttk.Frame(root, padding=10)
    frm.pack(fill="both", expand=True)
    frm.columnconfigure(1, weight=1)

    def row(r, label, var, browse, hint=""):
        ttk.Label(frm, text=label, font=("Segoe UI", 10, "bold")).grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var).grid(row=r, column=1, sticky="ew", **pad)
        if browse:
            ttk.Button(frm, text="Browse...", command=browse).grid(row=r, column=2, **pad)
        if hint:
            ttk.Label(frm, text=hint, foreground="#666").grid(row=r + 1, column=1, sticky="w", padx=10)

    def pick_xer():
        p = filedialog.askopenfilename(title="Updated P6 export", filetypes=[("P6 export", "*.xer *.gz *.zip"), ("All files", "*.*")],
                                       initialdir=os.path.dirname(v_xer.get()) or None)
        if p:
            v_xer.set(p)

    def pick_prev():
        p = filedialog.askdirectory(title="Folder with LAST WEEK's KPI files", initialdir=v_prev.get() or None)
        if p:
            v_prev.set(p)
            guess_out()

    def pick_prev_zip():
        p = filedialog.askopenfilename(title="Zip with LAST WEEK's KPI files", filetypes=[("Zip", "*.zip")])
        if p:
            v_prev.set(p)
            guess_out()

    def pick_out():
        p = filedialog.askdirectory(title="Output folder")
        if p:
            v_out.set(p)

    def guess_out():
        if not v_out.get():
            base = v_prev.get()
            base = os.path.dirname(base.rstrip("/\\")) if os.path.isdir(base) else os.path.dirname(base)
            v_out.set(os.path.join(base, "KPI Output"))

    row(0, "1. Updated P6 export (.xer)", v_xer, pick_xer, ".xer, or the same file compressed as .gz / .zip")
    ttk.Label(frm, text="2. Last week's KPI files", font=("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w", **pad)
    ttk.Entry(frm, textvariable=v_prev).grid(row=2, column=1, sticky="ew", **pad)
    bf = ttk.Frame(frm)
    bf.grid(row=2, column=2, **pad)
    ttk.Button(bf, text="Folder...", command=pick_prev).pack(side="left")
    ttk.Button(bf, text="Zip...", command=pick_prev_zip).pack(side="left", padx=(4, 0))
    ttk.Label(frm, text="Folder (or zip) containing last week's MEP, Rebar and Concrete .xlsx files", foreground="#666").grid(row=3, column=1, sticky="w", padx=10)
    row(4, "3. Output folder", v_out, pick_out, "New files are saved here (existing files with the same name are replaced)")
    ttk.Label(frm, text="4. Report date", font=("Segoe UI", 10, "bold")).grid(row=6, column=0, sticky="w", **pad)
    ttk.Entry(frm, textvariable=v_date, width=14).grid(row=6, column=1, sticky="w", **pad)
    ttk.Label(frm, text="Leave empty = Monday of the P6 data date. Or type YYYY-MM-DD (must be a Monday).", foreground="#666").grid(row=7, column=1, sticky="w", padx=10)

    btn = ttk.Button(frm, text="Update KPI files")
    btn.grid(row=8, column=1, sticky="w", pady=12, padx=10)
    openbtn = ttk.Button(frm, text="Open output folder", state="disabled")
    openbtn.grid(row=8, column=1, sticky="e", pady=12, padx=10)
    box = tk.Text(frm, height=14, wrap="word", font=("Consolas", 9), state="disabled", background="#f7f7f7")
    box.grid(row=9, column=0, columnspan=3, sticky="nsew", padx=10, pady=4)
    frm.rowconfigure(9, weight=1)

    def out(msg):
        def w():
            box.config(state="normal")
            box.insert("end", msg + "\n")
            box.see("end")
            box.config(state="disabled")
        root.after(0, w)

    def work():
        try:
            d = None
            if v_date.get().strip():
                d = dt.datetime.strptime(v_date.get().strip(), "%Y-%m-%d")
            outs, log = engine.run(v_xer.get(), v_prev.get(), v_out.get(), d, progress=out)
            out("")
            for o in outs:
                out("  saved: " + os.path.basename(o))
            if log.warnings:
                out("\n%d warning(s) - see the 'Warnings' sheet in the Changes_and_Warnings file:" % len(log.warnings))
                for s, m in log.warnings[:8]:
                    out("  [%s] %s" % (s, m))
                if len(log.warnings) > 8:
                    out("  ...")
            save_settings({"xer": v_xer.get(), "prev": v_prev.get()})
            root.after(0, lambda: openbtn.config(state="normal"))
        except Exception as e:
            out("\nERROR: %s" % e)
            if not isinstance(e, ValueError):
                out(traceback.format_exc())
        finally:
            root.after(0, lambda: btn.config(state="normal"))

    def go():
        if not (v_xer.get() and v_prev.get()):
            messagebox.showwarning("Missing input", "Please choose the P6 export and last week's KPI files.")
            return
        guess_out()
        box.config(state="normal"); box.delete("1.0", "end"); box.config(state="disabled")
        btn.config(state="disabled")
        threading.Thread(target=work, daemon=True).start()

    def open_out():
        try:
            os.startfile(v_out.get())
        except Exception:
            pass

    btn.config(command=go)
    openbtn.config(command=open_out)
    root.mainloop()


if __name__ == "__main__":
    if len(sys.argv) > 1:
        cli(sys.argv[1:])
    else:
        gui()
