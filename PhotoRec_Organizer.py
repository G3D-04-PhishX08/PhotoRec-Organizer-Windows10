# -*- coding: utf-8 -*-
"""
PhotoRec Organizer - versión corregida
Lee DOCX sin instalar python-docx, genera Excel si openpyxl está instalado
y siempre genera CSV compatible con Excel como respaldo.
No modifica los originales.
"""
import os, re, csv, shutil, zipfile, subprocess, tempfile, threading
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import xml.etree.ElementTree as ET

try:
    import fitz
except Exception:
    fitz = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except Exception:
    Workbook = None

EXTS = {".doc", ".docx", ".pdf", ".zip"}
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
MAX_CHARS = 15000

def clean(s):
    return re.sub(r"\s+", " ", (s or "").replace("\x00", " ")).strip()

def safe_name(s, fallback):
    s = clean(s)
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", s)
    s = re.sub(r"[^\w\sáéíóúÁÉÍÓÚñÑüÜ.-]", "", s)
    s = re.sub(r"\s+", "_", s).strip(" ._-")
    return (s[:85].strip(" ._-") or fallback)

def libreoffice():
    paths = [
        shutil.which("soffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    return next((p for p in paths if p and Path(p).exists()), None)

def docx_text(p):
    # DOCX es un ZIP: extraemos solo el XML del documento, sin modificarlo.
    with zipfile.ZipFile(p) as z:
        xml = z.read("word/document.xml")
    root = ET.fromstring(xml)
    paragraphs = []
    for para in root.findall(".//w:p", NS):
        words = [node.text or "" for node in para.findall(".//w:t", NS)]
        line = "".join(words).strip()
        if line:
            paragraphs.append(line)
    return clean("\n".join(paragraphs))

def doc_text(p):
    exe = libreoffice()
    if not exe:
        raise RuntimeError("Falta LibreOffice. Instálalo para leer archivos .DOC antiguos.")
    with tempfile.TemporaryDirectory() as td:
        profile = (Path(td) / "profile").as_uri()
        subprocess.run([exe, f"-env:UserInstallation={profile}", "--headless",
                        "--convert-to", "txt:Text", "--outdir", td, str(p)],
                       capture_output=True, timeout=90)
        txt = Path(td) / (p.stem + ".txt")
        if not txt.exists():
            raise RuntimeError("LibreOffice no pudo convertir este DOC; puede estar dañado.")
        return clean(txt.read_text(encoding="utf-8", errors="replace"))

def pdf_text(p):
    if fitz is None:
        raise RuntimeError("Falta PyMuPDF. Ejecuta INSTALAR_Y_ABRIR.bat.")
    with fitz.open(p) as doc:
        if doc.is_encrypted:
            raise RuntimeError("PDF protegido con contraseña.")
        return clean("\n".join(page.get_text("text") for page in list(doc)[:20]))[:MAX_CHARS]

def zip_text(p):
    with zipfile.ZipFile(p) as z:
        files = [i.filename for i in z.infolist() if not i.is_dir()]
        if not files:
            return "Archivo ZIP vacío"
        bad = z.testzip()
        msg = "ZIP válido. Archivos internos: " + "; ".join(files[:40])
        if bad:
            msg += " | ALERTA: posible archivo dañado: " + bad
        return clean(msg)

def title_from(text, fallback):
    if not text:
        return fallback
    # Primera línea con suficientes letras, evitando encabezados genéricos.
    for line in text.splitlines():
        line = clean(line)
        if sum(c.isalpha() for c in line) >= 5 and len(line) > 4:
            return safe_name(line[:100], fallback)
    words = re.findall(r"[A-Za-zÁÉÍÓÚáéíóúÑñÜü0-9-]+", text)
    return safe_name("_".join(words[:7]), fallback) if words else fallback

def analyze(p):
    ext = p.suffix.lower()
    try:
        if ext == ".docx":
            txt = docx_text(p)
            status = "DOCX leído" if txt else "DOCX sin texto extraíble o dañado"
        elif ext == ".doc":
            txt = doc_text(p)
            status = "DOC leído con LibreOffice"
        elif ext == ".pdf":
            txt = pdf_text(p)
            status = "PDF leído" if txt else "PDF sin texto; puede ser escaneado o estar dañado"
        else:
            txt = zip_text(p)
            status = "ZIP inspeccionado sin extraer"
        proposed = title_from(txt, p.stem) + ext
        return {"original": str(p), "name": p.name, "type": ext.upper(),
                "proposed": proposed, "status": status, "preview": txt[:500],
                "output": ""}
    except Exception as e:
        return {"original": str(p), "name": p.name, "type": ext.upper(),
                "proposed": p.name, "status": "NO LEÍDO: " + str(e),
                "preview": "", "output": ""}

def free_path(p):
    if not p.exists(): return p
    n = 2
    while True:
        q = p.with_name(f"{p.stem}_{n}{p.suffix}")
        if not q.exists(): return q
        n += 1

class App:
    def __init__(self, root):
        self.root = root
        root.title("PhotoRec Organizer - versión corregida")
        root.geometry("1150x720")
        self.src = tk.StringVar()
        self.out = tk.StringVar()
        self.results = []
        self.build()

    def build(self):
        f = ttk.Frame(self.root, padding=12); f.pack(fill="both", expand=True)
        ttk.Label(f, text="PhotoRec Organizer", font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(f, text="DOC · DOCX · PDF · ZIP | Los originales nunca se modifican").pack(anchor="w", pady=(0,10))
        for label, var, cmd in [("Carpeta recuperada:", self.src, self.pick_src),
                                ("Carpeta de salida:", self.out, self.pick_out)]:
            row = ttk.Frame(f); row.pack(fill="x", pady=3)
            ttk.Label(row, text=label, width=20).pack(side="left")
            ttk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True, padx=5)
            ttk.Button(row, text="Examinar...", command=cmd).pack(side="left")
        bar = ttk.Frame(f); bar.pack(fill="x", pady=9)
        self.scan = ttk.Button(bar, text="Analizar archivos", command=self.start); self.scan.pack(side="left")
        self.copy = ttk.Button(bar, text="Copiar y organizar", command=self.organize, state="disabled"); self.copy.pack(side="left", padx=7)
        self.excel = ttk.Button(bar, text="Guardar informe Excel/CSV", command=self.report, state="disabled"); self.excel.pack(side="left")
        self.prog = ttk.Progressbar(f, mode="determinate"); self.prog.pack(fill="x", pady=4)
        cols = ("name","type","proposed","status")
        self.tree = ttk.Treeview(f, columns=cols, show="headings", height=17)
        for c, title, width in [("name","Nombre original",210),("type","Tipo",75),("proposed","Nombre sugerido",280),("status","Resultado",500)]:
            self.tree.heading(c,text=title); self.tree.column(c,width=width)
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.preview)
        box = ttk.LabelFrame(f, text="Vista previa", padding=6); box.pack(fill="x", pady=8)
        self.prev = tk.Text(box, height=5, wrap="word"); self.prev.pack(fill="x")
        self.status = tk.StringVar(value="Selecciona la carpeta donde PhotoRec guardó los archivos.")
        ttk.Label(f, textvariable=self.status).pack(anchor="w")

    def pick_src(self):
        p = filedialog.askdirectory()
        if p:
            self.src.set(p)
            if not self.out.get(): self.out.set(str(Path(p).parent / "PhotoRec_Organizados"))
    def pick_out(self):
        p = filedialog.askdirectory()
        if p: self.out.set(p)

    def start(self):
        folder = Path(self.src.get())
        if not folder.is_dir():
            messagebox.showerror("Carpeta", "Selecciona una carpeta recuperada válida."); return
        self.results = []; self.tree.delete(*self.tree.get_children())
        self.scan.config(state="disabled"); self.copy.config(state="disabled"); self.excel.config(state="disabled")
        self.status.set("Buscando y analizando archivos...")
        def work():
            files = [p for p in folder.rglob("*") if p.is_file() and p.suffix.lower() in EXTS]
            self.root.after(0, lambda: self.prog.configure(maximum=max(1,len(files)), value=0))
            for i,p in enumerate(files,1):
                r = analyze(p); self.results.append(r)
                self.root.after(0, lambda x=r: self.add(x))
                self.root.after(0, lambda x=i: self.prog.configure(value=x))
            self.root.after(0, self.done)
        threading.Thread(target=work, daemon=True).start()

    def add(self,r):
        self.tree.insert("", "end", values=(r["name"],r["type"],r["proposed"],r["status"]))
    def done(self):
        self.scan.config(state="normal")
        self.copy.config(state="normal" if self.results else "disabled")
        self.excel.config(state="normal" if self.results else "disabled")
        ok = sum(1 for r in self.results if not r["status"].startswith("NO LEÍDO"))
        self.status.set(f"Finalizado: {len(self.results)} archivos encontrados; {ok} analizados.")
        if not self.results: messagebox.showinfo("Resultado","No se encontraron DOC, DOCX, PDF o ZIP en esa carpeta.")
    def preview(self,_=None):
        sel = self.tree.selection()
        if not sel: return
        r = self.results[self.tree.index(sel[0])]
        self.prev.delete("1.0","end")
        self.prev.insert("1.0", f"Original: {r['name']}\nPropuesta: {r['proposed']}\nEstado: {r['status']}\n\n{r['preview'] or '[Sin vista previa]'}")
    def organize(self):
        out = Path(self.out.get())
        if not self.results: return
        try:
            for r in self.results:
                src = Path(r["original"])
                folder = out / src.suffix.lower().replace(".","").upper()
                folder.mkdir(parents=True,exist_ok=True)
                dest = free_path(folder / r["proposed"])
                shutil.copy2(src,dest); r["output"] = str(dest)
            self.report(False)
            messagebox.showinfo("Listo",f"Copias organizadas en:\n{out}\n\nLos originales siguen intactos.")
        except Exception as e: messagebox.showerror("Error",str(e))
    def report(self, popup=True):
        if not self.results: return
        out = Path(self.out.get() or self.src.get()); out.mkdir(parents=True,exist_ok=True)
        headers = ["Nombre original","Ruta original","Tipo","Nombre sugerido","Estado","Vista previa","Copia organizada"]
        rows = [[r["name"],r["original"],r["type"],r["proposed"],r["status"],r["preview"],r["output"]] for r in self.results]
        csvpath = out / "Inventario_PhotoRec.csv"
        with csvpath.open("w",newline="",encoding="utf-8-sig") as fh:
            w=csv.writer(fh); w.writerow(headers); w.writerows(rows)
        xlsxpath = None
        if Workbook:
            wb=Workbook(); ws=wb.active; ws.title="Inventario"; ws.append(headers)
            for row in rows: ws.append(row)
            for cell in ws[1]:
                cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="1F4E78")
            for i,width in enumerate([28,55,12,42,55,65,55],1):
                ws.column_dimensions[get_column_letter(i)].width=width
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            xlsxpath=out/"Inventario_PhotoRec.xlsx"; wb.save(xlsxpath)
        if popup:
            msg = f"Informe CSV creado:\n{csvpath}"
            msg += f"\n\nExcel creado:\n{xlsxpath}" if xlsxpath else "\n\nNo está instalado openpyxl; el CSV se abre con Excel."
            messagebox.showinfo("Informe guardado",msg)

if __name__ == "__main__":
    root=tk.Tk()
    App(root)
    root.mainloop()
