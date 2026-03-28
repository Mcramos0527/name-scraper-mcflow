"""
NAME SEARCH SCRAPER — Powered by McFlow
Reads names from Excel, searches a target website, extracts matches, exports results.
"""

import logging
import threading
import time
import requests
from bs4 import BeautifulSoup
from pathlib import Path
from tkinter import (
    END, Frame, Label, StringVar,
    Text, Tk, Canvas, filedialog, ttk, Entry
)
import tkinter as tk
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO)

# ── Colors ────────────────────────────────────────────────────────────────────
C_BG_DEEP  = "#060D1A"
C_BG       = "#0A1628"
C_BG_CARD  = "#0F1F3A"
C_BORDER   = "#1A3A5C"
C_CYAN     = "#00D4FF"
C_CYAN_DIM = "#0099BB"
C_GREEN    = "#00E5A0"
C_AMBER    = "#FFB800"
C_RED      = "#FF4757"
C_PURPLE   = "#9B72CF"
C_TEXT     = "#E8F4FD"
C_TEXT_MID = "#8BB8D4"
C_TEXT_DIM = "#3D6A8A"
C_BTN_OFF  = "#0F2040"


class NameScraperApp:

    def __init__(self):
        self.root = Tk()
        self._processing = False
        self.path_input  = StringVar()
        self.path_output = StringVar(value=str(Path.home() / "NameScraper_Output"))
        self.url_target  = StringVar(value="https://books.toscrape.com")
        self._results    = []
        self._setup_window()
        self._setup_styles()
        self._build_ui()

    def _setup_window(self):
        self.root.title("NAME SCRAPER — Powered by McFlow")
        self.root.geometry("1100x740")
        self.root.minsize(960, 640)
        self.root.configure(bg=C_BG_DEEP)
        self.root.resizable(True, True)

    def _setup_styles(self):
        s = ttk.Style()
        s.theme_use("default")
        s.configure("Cyan.Horizontal.TProgressbar",
                    troughcolor=C_BG_CARD, background=C_CYAN,
                    thickness=3, borderwidth=0)
        s.configure("SCRAPER.Vertical.TScrollbar",
                    troughcolor=C_BG_DEEP, background=C_BORDER,
                    borderwidth=0, arrowcolor=C_TEXT_DIM)

    def _build_ui(self):
        self._build_sidebar()
        self._build_main_area()
        self._build_statusbar()

    # ── Sidebar ───────────────────────────────────────────────────────────────
    def _build_sidebar(self):
        self._sidebar = Frame(self.root, bg=C_BG, width=300)
        self._sidebar.pack(side="left", fill="y")
        self._sidebar.pack_propagate(False)
        Frame(self._sidebar, bg=C_BORDER, width=1).pack(side="right", fill="y")

        content = Frame(self._sidebar, bg=C_BG)
        content.pack(fill="both", expand=True)

        # Logo
        logo_f = Frame(content, bg=C_BG, pady=20)
        logo_f.pack(fill="x", padx=20)
        icon = Canvas(logo_f, width=40, height=40, bg=C_BG, highlightthickness=0)
        icon.pack(side="left")
        self._draw_icon(icon)
        txt = Frame(logo_f, bg=C_BG)
        txt.pack(side="left", padx=(10, 0))
        Label(txt, text="NAME SCRAPER", bg=C_BG, fg=C_TEXT,
              font=("Courier New", 13, "bold")).pack(anchor="w")
        Label(txt, text="powered by McFlow", bg=C_BG, fg=C_CYAN_DIM,
              font=("Courier New", 7)).pack(anchor="w")

        Frame(content, bg=C_BORDER, height=1).pack(fill="x", padx=20, pady=(0, 14))

        # Step 01 — Target URL
        self._build_config_panel(content)

        Frame(content, bg=C_BORDER, height=1).pack(fill="x", padx=20, pady=(12, 12))

        # Step 02 — Input file
        self._build_input_panel(content)

        Frame(content, bg=C_BORDER, height=1).pack(fill="x", padx=20, pady=(12, 12))

        # Output folder
        out_f = Frame(content, bg=C_BG)
        out_f.pack(fill="x", padx=20)
        Label(out_f, text="OUTPUT FOLDER", bg=C_BG, fg=C_TEXT_DIM,
              font=("Courier New", 7)).pack(anchor="w")
        row = Frame(out_f, bg=C_BG)
        row.pack(fill="x", pady=(4, 0))
        Entry(row, textvariable=self.path_output, bg=C_BG_CARD, fg=C_TEXT_MID,
              insertbackground=C_CYAN, relief="flat",
              font=("Courier New", 7)).pack(side="left", fill="x", expand=True)
        tk.Button(row, text="...", bg=C_BG_CARD, fg=C_CYAN, relief="flat",
                  font=("Courier New", 8), cursor="hand2",
                  command=self._browse_output).pack(side="left", padx=(4, 0))

        # Run button
        Frame(content, bg=C_BG, height=16).pack()
        self._btn = tk.Button(content, text="▶  RUN SCRAPER",
                               bg=C_BTN_OFF, fg=C_CYAN, relief="flat",
                               font=("Courier New", 10, "bold"), pady=12,
                               command=self._run, cursor="hand2")
        self._btn.pack(fill="x", padx=20)

        # Progress bar
        self._pb = ttk.Progressbar(content, style="Cyan.Horizontal.TProgressbar",
                                    mode="indeterminate")
        self._pb.pack(fill="x", padx=20, pady=(8, 0))

        # Bottom
        Frame(content, bg=C_BG).pack(fill="y", expand=True)
        bottom = Frame(content, bg=C_BG, pady=10)
        bottom.pack(fill="x", padx=20)
        tk.Button(bottom, text="⟳  RESET", bg=C_BG, fg=C_RED, relief="flat",
                  font=("Courier New", 8), cursor="hand2",
                  command=self._reset).pack(side="right")
        Label(content, text="v1.0.0  ·  Wave 1", bg=C_BG, fg=C_TEXT_DIM,
              font=("Courier New", 7)).pack(pady=(0, 8))

    def _draw_icon(self, canvas):
        canvas.create_oval(6, 6, 34, 34, outline=C_CYAN, width=1)
        canvas.create_oval(14, 14, 26, 26, fill=C_CYAN, outline="")
        canvas.create_line(26, 26, 36, 36, fill=C_CYAN, width=2)

    def _build_config_panel(self, parent):
        panel = Frame(parent, bg=C_BG)
        panel.pack(fill="x", padx=20)
        hdr = Frame(panel, bg=C_BG)
        hdr.pack(fill="x")
        Label(hdr, text="01", bg=C_BG, fg=C_CYAN,
              font=("Courier New", 16, "bold")).pack(side="left")
        info = Frame(hdr, bg=C_BG)
        info.pack(side="left", padx=(10, 0))
        Label(info, text="TARGET WEBSITE", bg=C_BG, fg=C_TEXT,
              font=("Courier New", 9, "bold")).pack(anchor="w")
        Label(info, text="URL to search against",
              bg=C_BG, fg=C_TEXT_DIM, font=("Courier New", 7)).pack(anchor="w")
        Entry(panel, textvariable=self.url_target, bg=C_BG_CARD, fg=C_CYAN,
              insertbackground=C_CYAN, relief="flat",
              font=("Courier New", 8)).pack(fill="x", pady=(8, 0))

    def _build_input_panel(self, parent):
        panel = Frame(parent, bg=C_BG)
        panel.pack(fill="x", padx=20)
        hdr = Frame(panel, bg=C_BG)
        hdr.pack(fill="x")
        Label(hdr, text="02", bg=C_BG, fg=C_AMBER,
              font=("Courier New", 16, "bold")).pack(side="left")
        info = Frame(hdr, bg=C_BG)
        info.pack(side="left", padx=(10, 0))
        Label(info, text="NAMES FILE", bg=C_BG, fg=C_TEXT,
              font=("Courier New", 9, "bold")).pack(anchor="w")
        Label(info, text="Excel with list of names to search",
              bg=C_BG, fg=C_TEXT_DIM, font=("Courier New", 7)).pack(anchor="w")
        row = Frame(panel, bg=C_BG)
        row.pack(fill="x", pady=(8, 0))
        Entry(row, textvariable=self.path_input, bg=C_BG_CARD, fg=C_TEXT_MID,
              insertbackground=C_CYAN, relief="flat",
              font=("Courier New", 7)).pack(side="left", fill="x", expand=True)
        tk.Button(row, text="LOAD", bg=C_BG_CARD, fg=C_CYAN, relief="flat",
                  font=("Courier New", 8), cursor="hand2",
                  command=self._browse_input).pack(side="left", padx=(6, 0))

    # ── Main area ─────────────────────────────────────────────────────────────
    def _build_main_area(self):
        main = Frame(self.root, bg=C_BG_DEEP)
        main.pack(side="left", fill="both", expand=True)

        # Metrics bar
        metrics_bar = Frame(main, bg=C_BG, height=50)
        metrics_bar.pack(fill="x")
        metrics_bar.pack_propagate(False)
        Frame(metrics_bar, bg=C_BORDER, height=1).pack(fill="x", side="bottom")
        inner = Frame(metrics_bar, bg=C_BG)
        inner.pack(fill="both", expand=True, padx=20)

        self._metrics = {}
        for key, label, color in [
            ("searched", "SEARCHED",  C_CYAN),
            ("found",    "MATCHES",   C_GREEN),
            ("notfound", "NOT FOUND", C_AMBER),
            ("errors",   "ERRORS",    C_RED),
            ("exported", "EXPORTED",  C_PURPLE),
        ]:
            col = Frame(inner, bg=C_BG)
            col.pack(side="left", padx=20)
            v = Label(col, text="---", bg=C_BG, fg=color,
                      font=("Courier New", 16, "bold"))
            v.pack()
            Label(col, text=label, bg=C_BG, fg=C_TEXT_DIM,
                  font=("Courier New", 7)).pack()
            self._metrics[key] = v

        # Header
        hdr = Frame(main, bg=C_BG_DEEP)
        hdr.pack(fill="x", padx=20, pady=(14, 6))
        Label(hdr, text="SYSTEM LOG", bg=C_BG_DEEP, fg=C_TEXT_DIM,
              font=("Courier New", 8)).pack(side="left")

        # Terminal
        term_frame = Frame(main, bg=C_BG_CARD)
        term_frame.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        title_bar = Frame(term_frame, bg="#0D1B2E", pady=6)
        title_bar.pack(fill="x")
        for col in ["#FF5F57", "#FEBC2E", "#28C840"]:
            c = Canvas(title_bar, width=12, height=12, bg="#0D1B2E",
                       highlightthickness=0)
            c.create_oval(2, 2, 10, 10, fill=col, outline="")
            c.pack(side="left", padx=(8, 2))
        Label(title_bar, text="scraper — process monitor", bg="#0D1B2E",
              fg=C_TEXT_DIM, font=("Courier New", 8)).pack(side="left", padx=10)

        txt_frame = Frame(term_frame, bg=C_BG_CARD)
        txt_frame.pack(fill="both", expand=True, padx=2, pady=2)

        scrollbar = ttk.Scrollbar(txt_frame, style="SCRAPER.Vertical.TScrollbar")
        scrollbar.pack(side="right", fill="y")

        self._log = Text(txt_frame, bg=C_BG_CARD, fg=C_GREEN,
                         font=("Courier New", 9), relief="flat",
                         state="disabled", wrap="word",
                         yscrollcommand=scrollbar.set,
                         insertbackground=C_CYAN, padx=12, pady=10)
        self._log.pack(fill="both", expand=True)
        scrollbar.config(command=self._log.yview)

        for tag, fg in [("cyan", C_CYAN), ("green", C_GREEN), ("amber", C_AMBER),
                         ("red", C_RED), ("dim", C_TEXT_DIM), ("white", C_TEXT),
                         ("purple", C_PURPLE)]:
            self._log.tag_config(tag, foreground=fg)

        self._log_line("scraper@mcflow:~$ system reset  ·  ready for new session", "dim")

    def _build_statusbar(self):
        bar = Frame(self.root, bg=C_BG, height=24)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        Frame(bar, bg=C_BORDER, height=1).pack(fill="x", side="top")
        self._status_var = StringVar(value="IDLE")
        Label(bar, textvariable=self._status_var, bg=C_BG, fg=C_TEXT_DIM,
              font=("Courier New", 7)).pack(side="right", padx=16)

    # ── Actions ───────────────────────────────────────────────────────────────
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select Names File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.path_input.set(path)
            self._log_line(f"  ✓ File loaded: {Path(path).name}", "cyan")

    def _browse_output(self):
        path = filedialog.askdirectory(title="Select Output Folder")
        if path:
            self.path_output.set(path)

    def _reset(self):
        self._processing = False
        self.path_input.set("")
        self._pb.stop()
        self._btn.config(bg=C_BTN_OFF, fg=C_CYAN, text="▶  RUN SCRAPER")
        for k in self._metrics:
            self._metrics[k].config(text="---")
        self._status_var.set("IDLE")
        self._results = []
        self._log.config(state="normal")
        self._log.delete("1.0", END)
        self._log.config(state="disabled")
        self._log_line("scraper@mcflow:~$ system reset  ·  ready for new session", "dim")

    def _run(self):
        if self._processing:
            return
        if not self.path_input.get():
            self._log_line("  ✗ No names file selected.", "red")
            return
        if not self.url_target.get():
            self._log_line("  ✗ No target URL specified.", "red")
            return
        self._processing = True
        self._pb.start(12)
        self._btn.config(bg=C_BG_CARD, fg=C_TEXT_DIM, text="⏳  SEARCHING...")
        self._status_var.set("PROCESSING")
        threading.Thread(target=self._scrape, daemon=True).start()

    def _scrape(self):
        try:
            self._log_line("\n  ── STARTING SCRAPER ───────────────────────────", "cyan")

            # Load names
            df = pd.read_excel(self.path_input.get())
            df.columns = [str(c).strip() for c in df.columns]
            name_col = df.columns[0]
            names = df[name_col].dropna().astype(str).tolist()
            self._log_line(f"  ✓ {len(names)} names loaded from file", "green")

            base_url = self.url_target.get().strip().rstrip("/")
            self._log_line(f"  → Target: {base_url}", "white")
            self._log_line(f"  → Starting search...\n", "white")

            results = []
            found = 0
            not_found = 0
            errors = 0

            session = requests.Session()
            session.headers.update({
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                              "AppleWebKit/537.36 (KHTML, like Gecko) "
                              "Chrome/120.0.0.0 Safari/537.36"
            })

            for i, name in enumerate(names, 1):
                try:
                    self._log_line(f"  [{i}/{len(names)}] Searching: {name}", "white")

                    # Try search endpoint patterns
                    search_urls = [
                        f"{base_url}/search?q={requests.utils.quote(name)}",
                        f"{base_url}/search?query={requests.utils.quote(name)}",
                        f"{base_url}/?s={requests.utils.quote(name)}",
                        f"{base_url}/catalogue/{name.lower().replace(' ','-')}_1/index.html",
                    ]

                    match_found = False
                    match_url = ""
                    match_data = {}

                    for search_url in search_urls:
                        try:
                            resp = session.get(search_url, timeout=8)
                            if resp.status_code == 200:
                                soup = BeautifulSoup(resp.text, "html.parser")
                                page_text = soup.get_text().lower()

                                if name.lower() in page_text:
                                    match_found = True
                                    match_url = search_url

                                    # Extract title/description if available
                                    title = soup.find("title")
                                    desc  = soup.find("meta", {"name": "description"})
                                    h1    = soup.find("h1")

                                    match_data = {
                                        "page_title": title.get_text().strip() if title else "",
                                        "description": desc["content"].strip() if desc and desc.get("content") else "",
                                        "heading": h1.get_text().strip() if h1 else "",
                                        "url": match_url,
                                    }
                                    break
                        except Exception:
                            continue

                    if match_found:
                        found += 1
                        results.append({
                            "Name": name,
                            "Status": "FOUND",
                            "URL": match_data.get("url", ""),
                            "Page Title": match_data.get("page_title", ""),
                            "Description": match_data.get("description", ""),
                            "Heading": match_data.get("heading", ""),
                        })
                        self._log_line(f"      ✓ MATCH FOUND → {match_data.get('url','')}", "green")
                    else:
                        not_found += 1
                        results.append({
                            "Name": name,
                            "Status": "NOT FOUND",
                            "URL": "", "Page Title": "",
                            "Description": "", "Heading": "",
                        })
                        self._log_line(f"      ⚠ No match found", "amber")

                    # Update metrics live
                    self.root.after(0, lambda f=found, nf=not_found, s=i:
                        self._update_metrics_live(s, f, nf, errors, ""))

                    time.sleep(0.3)  # respectful delay

                except Exception as e:
                    errors += 1
                    results.append({
                        "Name": name, "Status": "ERROR",
                        "URL": str(e), "Page Title": "",
                        "Description": "", "Heading": "",
                    })
                    self._log_line(f"      ✗ Error: {e}", "red")

            # Export
            self._log_line(f"\n  ── SEARCH COMPLETE ────────────────────────────", "cyan")
            self._log_line(f"  Total searched : {len(names)}", "white")
            self._log_line(f"  Matches found  : {found}", "green")
            self._log_line(f"  Not found      : {not_found}", "amber")
            self._log_line(f"  Errors         : {errors}", "red")
            self._log_line(f"\n  → Exporting results...", "white")

            out_path = self._export(results)
            self._log_line(f"  ✓ Results saved: {out_path}", "green")
            self._log_line(f"\n  ── SCRAPER COMPLETE ────────────────────────────", "cyan")

            self.root.after(0, lambda: self._update_metrics_live(
                len(names), found, not_found, errors, str(len(results))))
            self.root.after(0, lambda: self._btn.config(
                bg="#0A2818", fg=C_GREEN, text="✓  COMPLETE — RESULTS EXPORTED"))

        except Exception as e:
            self._log_line(f"  ✗ Fatal error: {e}", "red")
            self.root.after(0, lambda: self._btn.config(
                bg=C_BTN_OFF, fg=C_CYAN, text="▶  RUN SCRAPER"))
        finally:
            self._processing = False
            self.root.after(0, self._pb.stop)
            self.root.after(0, lambda: self._status_var.set("IDLE"))

    def _export(self, results):
        out_dir = Path(self.path_output.get())
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / "NameScraper_Results.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "Search Results"

        HDR_FILL   = PatternFill("solid", fgColor="060D1A")
        FOUND_FILL = PatternFill("solid", fgColor="0A2818")
        NF_FILL    = PatternFill("solid", fgColor="1A1200")
        ERR_FILL   = PatternFill("solid", fgColor="1A0A0A")
        GREY_FILL  = PatternFill("solid", fgColor="0F1F3A")

        thin   = Side(style="thin", color="1A3A5C")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Title
        ws.merge_cells("A1:F1")
        ws["A1"].value = "NAME SCRAPER — SEARCH RESULTS"
        ws["A1"].font  = Font(name="Courier New", bold=True, size=13, color="00D4FF")
        ws["A1"].fill  = PatternFill("solid", fgColor="060D1A")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 30

        headers = ["Name", "Status", "URL", "Page Title", "Description", "Heading"]
        for ci, h in enumerate(headers, 1):
            cell = ws.cell(row=2, column=ci, value=h)
            cell.font = Font(name="Courier New", bold=True, size=9, color="8BB8D4")
            cell.fill = HDR_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        ws.row_dimensions[2].height = 20

        for ri, row in enumerate(results, 3):
            status = row.get("Status", "")
            fill   = FOUND_FILL if status == "FOUND" else (NF_FILL if status == "NOT FOUND" else ERR_FILL)
            color  = "00E5A0" if status == "FOUND" else ("FFB800" if status == "NOT FOUND" else "FF4757")

            for ci, key in enumerate(["Name", "Status", "URL", "Page Title", "Description", "Heading"], 1):
                cell = ws.cell(row=ri, column=ci, value=row.get(key, ""))
                cell.fill   = fill if ci == 2 else GREY_FILL
                cell.font   = Font(name="Courier New", size=9,
                                    color=color if ci == 2 else "E8F4FD")
                cell.border = border
                cell.alignment = Alignment(horizontal="left", vertical="center",
                                            wrap_text=(ci in [3,4,5,6]))
            ws.row_dimensions[ri].height = 18

        widths = [25, 12, 45, 30, 40, 30]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        ws.freeze_panes = "A3"
        wb.save(out_path)
        return out_path

    def _update_metrics_live(self, searched, found, not_found, errors, exported):
        self._metrics["searched"].config(text=str(searched))
        self._metrics["found"].config(text=str(found))
        self._metrics["notfound"].config(text=str(not_found))
        self._metrics["errors"].config(text=str(errors))
        if exported:
            self._metrics["exported"].config(text=exported)

    def _log_line(self, text, tag="white"):
        def _write():
            self._log.config(state="normal")
            self._log.insert(END, text + "\n", tag)
            self._log.see(END)
            self._log.config(state="disabled")
        self.root.after(0, _write)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = NameScraperApp()
    app.run()
