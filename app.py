"""
App de escritorio: cruce de Actas de Entrega vs Certificados de Emergencia.

Uso:
    python app.py

Cargá las carpetas (o archivos) de actas y de certificados, procesá y exportá a Excel.
Requiere: pymupdf, openpyxl, pytesseract + Pillow (para OCR), tesseract-ocr + tesseract-ocr-spa.
"""

import os
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from motor import extraer_registro, cruzar, ResultadoCruce
from exportar import exportar_excel, ETIQUETAS

COLOR_FILA = {
    "OK": "#d7f4d7",
    "DISCREPANCIA": "#fff3c4",
    "ACTA_SIN_CERTIFICADO": "#ffd4d4",
    "CERTIFICADO_SIN_ACTA": "#f6dada",
}


def listar_pdfs(paths):
    pdfs = []
    for p in paths:
        if os.path.isdir(p):
            for f in sorted(os.listdir(p)):
                if f.lower().endswith(".pdf"):
                    pdfs.append(os.path.join(p, f))
        elif p.lower().endswith(".pdf"):
            pdfs.append(p)
    return pdfs


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Cruce Actas de Entrega ↔ Certificados de Emergencia")
        self.geometry("1180x680")
        self.actas_paths = []
        self.cert_paths = []
        self.resultados: list[ResultadoCruce] = []
        self._build()

    def _build(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")

        ttk.Button(top, text="Cargar ACTAS (carpeta)", command=self.cargar_actas_dir).grid(row=0, column=0, padx=4)
        ttk.Button(top, text="Cargar ACTAS (archivos)", command=self.cargar_actas_files).grid(row=0, column=1, padx=4)
        self.lbl_actas = ttk.Label(top, text="0 actas")
        self.lbl_actas.grid(row=0, column=2, padx=8)

        ttk.Button(top, text="Cargar CERTIFICADOS (carpeta)", command=self.cargar_cert_dir).grid(row=1, column=0, padx=4, pady=4)
        ttk.Button(top, text="Cargar CERTIFICADOS (archivos)", command=self.cargar_cert_files).grid(row=1, column=1, padx=4)
        self.lbl_cert = ttk.Label(top, text="0 certificados")
        self.lbl_cert.grid(row=1, column=2, padx=8)

        acc = ttk.Frame(self, padding=(10, 0))
        acc.pack(fill="x")
        self.btn_proc = ttk.Button(acc, text="▶ Procesar y cruzar", command=self.procesar)
        self.btn_proc.pack(side="left", padx=4)
        self.btn_exp = ttk.Button(acc, text="⬇ Exportar a Excel", command=self.exportar, state="disabled")
        self.btn_exp.pack(side="left", padx=4)
        self.progress = ttk.Progressbar(acc, mode="determinate", length=300)
        self.progress.pack(side="left", padx=12)
        self.lbl_status = ttk.Label(acc, text="Listo.")
        self.lbl_status.pack(side="left", padx=8)

        cols = ("estado", "clave", "dif", "prod_a", "prod_c", "est_a", "est_c", "fecha")
        self.tree = ttk.Treeview(self, columns=cols, show="headings", height=20)
        encabezados = {
            "estado": "Estado", "clave": "RENSPA/CUIT", "dif": "Diferencias",
            "prod_a": "Productor (acta)", "prod_c": "Productor (cert.)",
            "est_a": "Establec. (acta)", "est_c": "Establec. (cert.)", "fecha": "Fecha entrega",
        }
        anchos = {"estado": 150, "clave": 130, "dif": 230, "prod_a": 150,
                  "prod_c": 150, "est_a": 140, "est_c": 140, "fecha": 95}
        for c in cols:
            self.tree.heading(c, text=encabezados[c])
            self.tree.column(c, width=anchos[c], anchor="w")
        for estado, color in COLOR_FILA.items():
            self.tree.tag_configure(estado, background=color)
        self.tree.pack(fill="both", expand=True, padx=10, pady=10)

        self.lbl_resumen = ttk.Label(self, text="", padding=(10, 0, 10, 10))
        self.lbl_resumen.pack(fill="x")

    # --- carga ---
    def cargar_actas_dir(self):
        d = filedialog.askdirectory(title="Carpeta de ACTAS")
        if d:
            self.actas_paths = listar_pdfs([d])
            self.lbl_actas.config(text=f"{len(self.actas_paths)} actas")

    def cargar_actas_files(self):
        fs = filedialog.askopenfilenames(title="Archivos de ACTAS", filetypes=[("PDF", "*.pdf")])
        if fs:
            self.actas_paths = list(fs)
            self.lbl_actas.config(text=f"{len(self.actas_paths)} actas")

    def cargar_cert_dir(self):
        d = filedialog.askdirectory(title="Carpeta de CERTIFICADOS")
        if d:
            self.cert_paths = listar_pdfs([d])
            self.lbl_cert.config(text=f"{len(self.cert_paths)} certificados")

    def cargar_cert_files(self):
        fs = filedialog.askopenfilenames(title="Archivos de CERTIFICADOS", filetypes=[("PDF", "*.pdf")])
        if fs:
            self.cert_paths = list(fs)
            self.lbl_cert.config(text=f"{len(self.cert_paths)} certificados")

    # --- proceso ---
    def procesar(self):
        if not self.actas_paths or not self.cert_paths:
            messagebox.showwarning("Faltan archivos", "Cargá al menos un acta y un certificado.")
            return
        self.btn_proc.config(state="disabled")
        self.btn_exp.config(state="disabled")
        threading.Thread(target=self._procesar_worker, daemon=True).start()

    def _procesar_worker(self):
        try:
            total = len(self.actas_paths) + len(self.cert_paths)
            self.progress.config(maximum=total, value=0)
            actas, certs = [], []
            for p in self.actas_paths:
                self._set_status(f"Leyendo acta: {os.path.basename(p)}")
                actas.append(extraer_registro(p, "acta"))
                self._tick()
            for p in self.cert_paths:
                self._set_status(f"Leyendo certificado: {os.path.basename(p)}")
                certs.append(extraer_registro(p, "certificado"))
                self._tick()
            self.resultados = cruzar(actas, certs)
            self.after(0, self._pintar_resultados)
            self._set_status("Listo.")
        except Exception:
            err = traceback.format_exc()
            self.after(0, lambda: messagebox.showerror("Error", err))
        finally:
            self.after(0, lambda: self.btn_proc.config(state="normal"))
            self.after(0, lambda: self.btn_exp.config(state="normal" if self.resultados else "disabled"))

    def _tick(self):
        self.after(0, lambda: self.progress.step(1))

    def _set_status(self, t):
        self.after(0, lambda: self.lbl_status.config(text=t))

    def _pintar_resultados(self):
        self.tree.delete(*self.tree.get_children())
        conteo = {}
        for r in self.resultados:
            conteo[r.estado] = conteo.get(r.estado, 0) + 1
            a, c = r.acta, r.certificado
            difs = "; ".join(f"{campo}≠" for campo, _, _ in r.diferencias)
            self.tree.insert("", "end", tags=(r.estado,), values=(
                ETIQUETAS.get(r.estado, r.estado), r.clave, difs,
                a.productor if a else "", c.productor if c else "",
                a.establecimiento if a else "", c.establecimiento if c else "",
                a.fecha_entrega if a else "",
            ))
        resumen = "  |  ".join(f"{ETIQUETAS[k]}: {conteo.get(k, 0)}"
                               for k in ["OK", "DISCREPANCIA", "ACTA_SIN_CERTIFICADO", "CERTIFICADO_SIN_ACTA"])
        self.lbl_resumen.config(text=f"Total: {len(self.resultados)}   |   {resumen}")

    def exportar(self):
        if not self.resultados:
            return
        f = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")],
                                         initialfile="cruce_actas_certificados.xlsx")
        if f:
            exportar_excel(self.resultados, f)
            messagebox.showinfo("Exportado", f"Reporte guardado en:\n{f}")


if __name__ == "__main__":
    App().mainloop()
