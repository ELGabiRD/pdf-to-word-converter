#!/usr/bin/env python3
"""PDF → Word Converter — Aplicación de escritorio"""

import sys
import os
import subprocess
import importlib.util
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import datetime


# ── Bootstrap: instala pdf2docx si no está ────────────────────────────────────
def _bootstrap():
    if importlib.util.find_spec("pdf2docx") is not None:
        return

    splash = tk.Tk()
    splash.title("PDF → Word · Preparando...")
    splash.geometry("420x115")
    splash.resizable(False, False)
    splash.configure(bg="#0d1117")
    splash.eval("tk::PlaceWindow . center")

    tk.Label(
        splash,
        text="Instalando pdf2docx — primera vez, un momento...",
        font=("Segoe UI", 10),
        fg="#8b949e",
        bg="#0d1117",
    ).pack(pady=(22, 8))

    lbl = tk.Label(
        splash,
        text="⏳  Ejecutando: pip install pdf2docx",
        font=("Consolas", 9),
        fg="#58a6ff",
        bg="#0d1117",
    )
    lbl.pack()
    splash.update()

    try:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "pdf2docx", "--quiet"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        lbl.config(text="✅  ¡Instalado! Iniciando la aplicación...", fg="#3fb950")
    except subprocess.CalledProcessError:
        lbl.config(
            text="❌  Error al instalar. Ejecuta: pip install pdf2docx", fg="#f85149"
        )
        splash.after(5000, splash.destroy)
        splash.mainloop()
        sys.exit(1)

    splash.after(900, splash.destroy)
    splash.mainloop()


_bootstrap()

# ── Paleta GitHub Dark ────────────────────────────────────────────────────────
BG      = "#0d1117"
SURF    = "#161b22"
SURF2   = "#1c2128"
BORDER  = "#30363d"
ACCENT  = "#58a6ff"
ACCH    = "#79c0ff"
SUCCESS = "#3fb950"
ERROR   = "#f85149"
WARN    = "#d29922"
TEXT    = "#e6edf3"
DIM     = "#8b949e"
BTN     = "#21262d"
BTNH    = "#30363d"
FF      = "Segoe UI"


# ── Fila de archivo en la lista ───────────────────────────────────────────────
class FileRow:
    def __init__(self, parent: tk.Frame, path: str, idx: int):
        self.path   = path
        self.status = "pending"

        row_bg = BG if idx % 2 == 0 else SURF

        self._frame = tk.Frame(parent, bg=row_bg)
        self._frame.pack(fill="x")
        self._frame.columnconfigure(1, weight=1)

        self._icon = tk.Label(
            self._frame, text="⏳", font=(FF, 10),
            bg=row_bg, fg=TEXT, width=3
        )
        self._icon.grid(row=0, column=0, padx=(8, 0), pady=4)

        self._name = tk.Label(
            self._frame, text=Path(path).name,
            font=(FF, 9), fg=TEXT, bg=row_bg, anchor="w"
        )
        self._name.grid(row=0, column=1, padx=4, pady=4, sticky="ew")

        self._info = tk.Label(
            self._frame, text="En espera",
            font=(FF, 8), fg=DIM, bg=row_bg, anchor="e"
        )
        self._info.grid(row=0, column=2, padx=(0, 10), pady=4, sticky="e")

    def set_converting(self):
        self.status = "busy"
        self._icon.config(text="🔄")
        self._info.config(text="Convirtiendo...", fg=WARN)

    def set_done(self, out_name: str):
        self.status = "done"
        self._icon.config(text="✅")
        self._info.config(text=f"→ {out_name}", fg=SUCCESS)

    def set_error(self, msg: str):
        self.status = "error"
        self._icon.config(text="❌")
        msg_short = msg[:40] + "…" if len(msg) > 40 else msg
        self._info.config(text=f"Error: {msg_short}", fg=ERROR)


# ── Aplicación principal ──────────────────────────────────────────────────────
class PDFConverter(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("PDF → Word Converter")
        self.geometry("820x660")
        self.minsize(640, 520)
        self.configure(bg=BG)

        self._files:   list[dict] = []
        self._out_dir  = tk.StringVar()
        self._status   = tk.StringVar(value="Listo — agrega archivos PDF para comenzar")
        self._busy     = False
        self._empty_lbl = None

        self._build()
        self._center()
        self._init_dnd()
        self._bind_mousewheel()

    def _center(self):
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x  = (sw - self.winfo_width())  // 2
        y  = (sh - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    # ── Drag & Drop opcional (tkinterdnd2) ────────────────────────────────────
    def _init_dnd(self):
        try:
            from tkinterdnd2 import DND_FILES  # type: ignore
            self._dz.drop_target_register(DND_FILES)
            self._dz.dnd_bind("<<Drop>>", self._on_drop)
            self._dz_hint.config(
                text="Arrastra archivos PDF aquí\no haz clic para seleccionar"
            )
        except Exception:
            self._dz_hint.config(
                text="Haz clic aquí para seleccionar archivos PDF"
            )

    def _on_drop(self, event):
        import re
        for p in re.findall(r"\{[^}]+\}|\S+", event.data):
            p = p.strip("{}")
            if p.lower().endswith(".pdf") and os.path.isfile(p):
                self._add(p)

    # ── Scroll con rueda del ratón ────────────────────────────────────────────
    def _bind_mousewheel(self):
        def _scroll(event):
            self._canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        self._canvas.bind("<MouseWheel>", _scroll)
        self._list_frame.bind("<MouseWheel>", _scroll)

    # ── Construcción UI ───────────────────────────────────────────────────────
    def _build(self):
        self._build_header()
        self._build_dropzone()
        self._build_list()
        self._build_controls()
        self._build_log()
        self._build_statusbar()

    def _build_header(self):
        hdr = tk.Frame(self, bg=SURF2, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        tk.Label(
            hdr, text="  PDF  →  WORD",
            font=(FF, 15, "bold"), fg=ACCENT, bg=SURF2
        ).pack(side="left", padx=16)

        tk.Label(
            hdr, text="Conversión fiel al original · pdf2docx",
            font=(FF, 8), fg=DIM, bg=SURF2
        ).pack(side="left", pady=20)

        tk.Label(hdr, text="v1.0  ", font=(FF, 8), fg=DIM, bg=SURF2).pack(side="right")

    def _build_dropzone(self):
        wrap = tk.Frame(self, bg=BG, padx=16, pady=12)
        wrap.pack(fill="x")

        self._dz = tk.Canvas(
            wrap, bg=SURF, height=100,
            highlightthickness=2, highlightbackground=BORDER,
            cursor="hand2"
        )
        self._dz.pack(fill="x")
        self._dz.bind("<Button-1>", lambda e: self._browse())
        self._dz.bind("<Enter>",    lambda e: self._dz.config(highlightbackground=ACCENT))
        self._dz.bind("<Leave>",    lambda e: self._dz.config(highlightbackground=BORDER))

        tk.Label(self._dz, text="📄", font=(FF, 28), bg=SURF, fg=ACCENT).place(
            relx=0.5, rely=0.27, anchor="center"
        )
        self._dz_hint = tk.Label(
            self._dz, text="Cargando…", font=(FF, 9), fg=DIM, bg=SURF
        )
        self._dz_hint.place(relx=0.5, rely=0.72, anchor="center")

    def _build_list(self):
        wrap = tk.Frame(self, bg=BG, padx=16)
        wrap.pack(fill="both", expand=True)

        # Cabecera
        hdr = tk.Frame(wrap, bg=BG)
        hdr.pack(fill="x", pady=(0, 4))

        tk.Label(
            hdr, text="Archivos en cola",
            font=(FF, 9, "bold"), fg=TEXT, bg=BG
        ).pack(side="left")

        self._cnt_lbl = tk.Label(hdr, text="(0)", font=(FF, 8), fg=DIM, bg=BG)
        self._cnt_lbl.pack(side="left", padx=6)

        self._mk_btn(hdr, "✕  Limpiar lista", self._clear, small=True).pack(side="right")

        # Área desplazable
        outer = tk.Frame(
            wrap, bg=SURF,
            highlightthickness=1, highlightbackground=BORDER
        )
        outer.pack(fill="both", expand=True)

        self._canvas = tk.Canvas(outer, bg=SURF, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=vsb.set)
        self._canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._list_frame = tk.Frame(self._canvas, bg=SURF)
        self._win_id = self._canvas.create_window(
            (0, 0), window=self._list_frame, anchor="nw"
        )
        self._list_frame.bind(
            "<Configure>",
            lambda e: self._canvas.configure(scrollregion=self._canvas.bbox("all"))
        )
        self._canvas.bind(
            "<Configure>",
            lambda e: self._canvas.itemconfig(self._win_id, width=e.width)
        )

        # Placeholder vacío
        self._show_empty()

    def _show_empty(self):
        self._empty_lbl = tk.Label(
            self._list_frame,
            text="No hay archivos. Agrega PDFs con el área de arriba.",
            font=(FF, 9), fg=DIM, bg=SURF, pady=24
        )
        self._empty_lbl.pack()

    def _build_controls(self):
        f = tk.Frame(self, bg=BG, padx=16, pady=8)
        f.pack(fill="x")

        tk.Label(f, text="Carpeta de salida:", font=(FF, 9), fg=DIM, bg=BG).pack(side="left")

        out_e = tk.Entry(
            f, textvariable=self._out_dir,
            bg=SURF, fg=TEXT, insertbackground=TEXT,
            font=(FF, 9), bd=0, relief="flat",
            highlightthickness=1, highlightbackground=BORDER
        )
        out_e.pack(side="left", fill="x", expand=True, padx=6, ipady=5)

        self._mk_btn(f, "📁", self._browse_out, small=True).pack(side="left", padx=(0, 10))

        self._cvt_btn = self._mk_btn(f, "⚡  Convertir a Word", self._start, accent=True)
        self._cvt_btn.pack(side="right")

    def _build_log(self):
        f = tk.Frame(self, bg=BG, padx=16)
        f.pack(fill="x")

        tk.Label(f, text="Registro de conversión", font=(FF, 8, "bold"),
                 fg=DIM, bg=BG).pack(anchor="w")

        outer = tk.Frame(f, bg=SURF, highlightthickness=1, highlightbackground=BORDER)
        outer.pack(fill="x", pady=(2, 8))

        self._log_txt = tk.Text(
            outer, height=4, bg=SURF, fg=DIM,
            font=("Consolas", 8), bd=0, state="disabled",
            highlightthickness=0, wrap="word"
        )
        lvsb = ttk.Scrollbar(outer, orient="vertical", command=self._log_txt.yview)
        self._log_txt.configure(yscrollcommand=lvsb.set)
        self._log_txt.pack(side="left", fill="x", expand=True, padx=6, pady=4)
        lvsb.pack(side="right", fill="y")

        self._log_txt.tag_config("ok",  foreground=SUCCESS)
        self._log_txt.tag_config("err", foreground=ERROR)
        self._log_txt.tag_config("dim", foreground=DIM)

    def _build_statusbar(self):
        bar = tk.Frame(self, bg=SURF2, height=26)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)

        tk.Label(
            bar, textvariable=self._status,
            font=(FF, 8), fg=DIM, bg=SURF2
        ).pack(side="left", padx=10)

        self._prog = ttk.Progressbar(bar, length=200, mode="determinate")
        self._prog.pack(side="right", padx=10, pady=4)

    def _mk_btn(self, parent, text, cmd, small=False, accent=False):
        bg  = ACCENT if accent else BTN
        fg  = BG     if accent else TEXT
        hov = ACCH   if accent else BTNH
        sz  = 9      if small   else 10
        w   = "bold" if accent  else "normal"
        px  = 12     if accent  else 7

        lbl = tk.Label(
            parent, text=text,
            font=(FF, sz, w), fg=fg, bg=bg,
            padx=px, pady=4, cursor="hand2"
        )
        lbl.bind("<Button-1>", lambda e: cmd())
        lbl.bind("<Enter>",    lambda e: lbl.config(bg=hov))
        lbl.bind("<Leave>",    lambda e: lbl.config(bg=bg))
        return lbl

    # ── Acciones ──────────────────────────────────────────────────────────────
    def _browse(self):
        paths = filedialog.askopenfilenames(
            title="Seleccionar archivos PDF",
            filetypes=[("PDF", "*.pdf"), ("Todos los archivos", "*.*")],
        )
        for p in paths:
            self._add(p)

    def _add(self, path: str):
        if any(f["path"] == path for f in self._files):
            return
        # Quitar placeholder vacío
        if self._empty_lbl is not None:
            self._empty_lbl.destroy()
            self._empty_lbl = None

        idx = len(self._files)
        row = FileRow(self._list_frame, path, idx)
        self._files.append({"path": path, "row": row})

        n = len(self._files)
        self._cnt_lbl.config(text=f"({n})")
        self._status.set(f"{n} archivo(s) en cola — haz clic en 'Convertir a Word'")

    def _clear(self):
        if self._busy:
            return
        for w in self._list_frame.winfo_children():
            w.destroy()
        self._files.clear()
        self._cnt_lbl.config(text="(0)")
        self._prog["value"] = 0
        self._status.set("Lista limpiada")
        self._empty_lbl = None
        self._show_empty()

    def _browse_out(self):
        d = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if d:
            self._out_dir.set(d)

    def _start(self):
        if self._busy:
            return

        pending = [f for f in self._files if f["row"].status == "pending"]
        if not pending:
            if not self._files:
                messagebox.showwarning("Sin archivos", "Agrega archivos PDF primero.")
            else:
                messagebox.showinfo("Ya convertidos", "Todos los archivos ya fueron procesados.")
            return

        self._busy = True
        self._cvt_btn.config(text="⏳  Convirtiendo...")
        threading.Thread(target=self._run, args=(pending,), daemon=True).start()

    # ── Hilo de conversión ────────────────────────────────────────────────────
    def _run(self, pending: list):
        from pdf2docx import Converter  # import diferido (post-bootstrap)

        total  = len(pending)
        done   = 0
        errors = 0
        final_dir = None

        for i, finfo in enumerate(pending):
            path = finfo["path"]
            row: FileRow = finfo["row"]

            _name = Path(path).name
            _i    = i

            self.after(0, row.set_converting)
            self.after(
                0,
                lambda n=_name, idx=_i: self._status.set(
                    f"Convirtiendo {idx + 1}/{total}: {n}"
                ),
            )

            out_dir   = self._out_dir.get().strip() or str(Path(path).parent)
            final_dir = out_dir
            out_path  = self._unique_path(out_dir, Path(path).stem, ".docx")

            ts = datetime.now().strftime("%H:%M:%S")
            try:
                cv = Converter(path)
                cv.convert(out_path)
                cv.close()
                done += 1
                _oname = Path(out_path).name
                self.after(0, lambda r=row, on=_oname: r.set_done(on))
                self.after(
                    0,
                    lambda n=_name, on=_oname, t=ts: self._log(
                        f"[{t}] ✅  {n}  →  {on}\n", "ok"
                    ),
                )
            except Exception as exc:
                errors += 1
                emsg = str(exc)[:100]
                self.after(0, lambda r=row, e=emsg: r.set_error(e))
                self.after(
                    0,
                    lambda n=_name, e=emsg, t=ts: self._log(
                        f"[{t}] ❌  {n}: {e}\n", "err"
                    ),
                )

            _pct = (i + 1) / total * 100
            self.after(0, lambda v=_pct: self._prog.configure(value=v))

        _done, _errors, _dir = done, errors, final_dir

        def _finish():
            self._busy = False
            self._cvt_btn.config(text="⚡  Convertir a Word")
            self._status.set(
                f"Completado — ✅ {_done} convertido(s)   ❌ {_errors} error(es)"
            )
            self._log(
                f"\n── Resumen: {_done} OK, {_errors} errores ──\n", "dim"
            )
            if _done > 0 and _dir:
                ans = messagebox.askokcancel(
                    "¡Conversión completada!",
                    f"{_done} archivo(s) convertido(s) exitosamente.\n\n"
                    f"Guardado en:\n{_dir}\n\n¿Abrir carpeta de destino?",
                )
                if ans:
                    os.startfile(_dir)

        self.after(0, _finish)

    @staticmethod
    def _unique_path(directory: str, stem: str, ext: str) -> str:
        p = Path(directory) / f"{stem}{ext}"
        k = 1
        while p.exists():
            p = Path(directory) / f"{stem}_{k}{ext}"
            k += 1
        return str(p)

    def _log(self, text: str, tag: str = "dim"):
        self._log_txt.config(state="normal")
        self._log_txt.insert("end", text, tag)
        self._log_txt.see("end")
        self._log_txt.config(state="disabled")


# ── Entry point ───────────────────────────────────────────────────────────────
def main():
    app = PDFConverter()

    style = ttk.Style(app)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    style.configure(
        "Vertical.TScrollbar",
        background=BTN, troughcolor=SURF,
        arrowcolor=DIM, bordercolor=BORDER,
    )
    style.configure(
        "TProgressbar",
        background=ACCENT, troughcolor=SURF, bordercolor=BORDER,
    )

    app.mainloop()


if __name__ == "__main__":
    main()
