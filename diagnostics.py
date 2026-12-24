import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path
from tkinter import ttk, messagebox
import tkinter as tk

logger=logging.getLogger("correosjapon")
logpath=None

def setup(folder):
    global logpath
    logpath=Path(folder)/"errores.log"
    if not logger.handlers:
        handler=RotatingFileHandler(logpath,maxBytes=500000,backupCount=2,encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
        logger.addHandler(handler)
        logger.setLevel(logging.INFO)
        logger.propagate=False

def report(operation, exc):
    # Do not store exception messages: browser errors may contain private URLs.
    # Se registra la última línea propia, no la interna de Playwright.
    tb=exc.__traceback__;own=None
    here=Path(__file__).resolve().parent
    while tb:
        if Path(tb.tb_frame.f_code.co_filename).resolve().parent==here: own=tb
        if tb.tb_next is None: break
        tb=tb.tb_next
    tb=own or tb
    location=f"{Path(tb.tb_frame.f_code.co_filename).name}:{tb.tb_lineno}" if tb else "-"
    logger.error("%s | %s | %s",operation,type(exc).__name__,location)

def install(root, frame, db, get_page, status):
    def callback_error(kind, exc, tb):
        report("Interfaz",exc)
        status.set("Error de interfaz: "+kind.__name__+". Consulte Centro de errores.")
    root.report_callback_exception=callback_error
    def show():
        win=tk.Toplevel(root);win.title("Centro de errores");win.geometry("850x480")
        area=tk.Text(win,wrap="word");area.pack(fill="both",expand=True)
        def refresh():
            area.configure(state="normal");area.delete("1.0","end")
            try:
                content=logpath.read_text(encoding="utf-8") if logpath.exists() else "Sin errores registrados."
                area.insert("1.0",content)
            except OSError as exc:
                area.insert("1.0","No se pudo leer el registro: "+type(exc).__name__)
            area.configure(state="disabled")
        ttk.Button(win,text="Actualizar",command=refresh).pack()
        refresh()
    def diagnose():
        results=[]
        try:
            result=db.execute("PRAGMA quick_check").fetchone()
            results.append("SQLite: "+("OK" if result==("ok",) else "ERROR de integridad"))
            duplicates=db.execute("SELECT count(*) FROM (SELECT lower(email) FROM apologies GROUP BY lower(email) HAVING count(*)>1)").fetchone()[0]
            results.append("Grupos de correos duplicados: "+str(duplicates))
            if duplicates: logger.error("Diagnóstico | Duplicados locales")
        except Exception as exc:
            report("Diagnóstico SQLite",exc);results.append("SQLite: ERROR "+type(exc).__name__)
        try:
            page=get_page()
            results.append("Outlook: pestaña disponible (sesión no verificada)" if page and not page.is_closed() and page.url.startswith(("https://outlook.cloud.microsoft/","https://outlook.office.com/")) else "Outlook: sin pestaña válida")
        except Exception as exc:
            report("Diagnóstico Outlook",exc);results.append("Outlook: ERROR "+type(exc).__name__)
        results.append("Respuestas y envíos: verificación manual obligatoria.")
        messagebox.showinfo("Diagnóstico local","\n".join(results),parent=root)
    bar=ttk.Frame(frame);bar.pack(fill="x",pady=5)
    ttk.Button(bar,text="Centro de errores",command=show).pack(side="left",padx=4)
    ttk.Button(bar,text="Ejecutar diagnóstico",command=diagnose).pack(side="left",padx=4)
