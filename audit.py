from diagnostics import report
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook

def safe_cell(value):
    if isinstance(value,str) and value.startswith(("=","+","-","@","\t","\r")):
        return "'"+value
    return value

def install_audit(root, frame, db, tree, campaign, refresh, capture, status):
    db.execute("CREATE TABLE IF NOT EXISTS audit (event TEXT, detail TEXT, at TEXT DEFAULT CURRENT_TIMESTAMP)")
    db.commit()
    running=False
    timer=None
    def log(event, detail=""):
        db.execute("INSERT INTO audit(event,detail) VALUES(?,?)",(event,detail))
        db.commit()
    def tick():
        nonlocal timer
        if not running:return
        capture()
        timer=root.after(4000,tick)
    def start():
        nonlocal running
        if running:return
        if not campaign.get():
            messagebox.showwarning("Búsqueda","Prepare primero la búsqueda de enviados.");return
        running=True
        log("Captura asistida iniciada",campaign.get())
        tick()
    def stop():
        nonlocal running,timer
        running=False
        if timer is not None:
            root.after_cancel(timer);timer=None
        log("Captura asistida detenida")
        status.set("Captura detenida. Cobertura no certificada.")
    def next_candidate():
        refresh()
        for item in tree.get_children():
            if tree.item(item,"values")[1]=="Candidato manual":
                tree.selection_set(item);tree.focus(item);tree.see(item)
                status.set("Candidato seleccionado. Revise el historial antes de preparar la disculpa.")
                return
        status.set("No hay candidatos manuales en esta búsqueda.")
    def dashboard():
        win=tk.Toplevel(root);win.title("Auditoría local");win.geometry("620x420")
        text=tk.Text(win,wrap="word");text.pack(fill="both",expand=True)
        lines=["REGISTRO LOCAL — NO CERTIFICA COBERTURA DE OUTLOOK","", "Filas capturadas por estado:"]
        for state,n in db.execute("SELECT status,count(*) FROM revision WHERE campaign=? GROUP BY status",(campaign.get(),)):
            lines.append(f"{state}: {n}")
        lines.extend(["","Disculpas registradas (todas las búsquedas):"])
        for state,n in db.execute("SELECT state,count(*) FROM apologies GROUP BY state"):
            lines.append(f"{state}: {n}")
        lines.extend(["","La captura asistida solo lee filas visibles. Desplace Outlook manualmente.","No existe envío masivo habilitado."])
        text.insert("1.0","\n".join(lines));text.configure(state="disabled")
    def export():
        path=filedialog.asksaveasfilename(parent=root,defaultextension=".xlsx",filetypes=[("Excel","*.xlsx")])
        if not path:return
        wb=Workbook();ws=wb.active;ws.title="Revisión"
        for sheet,headers,query in [(ws,["Búsqueda","Evidencia","Estado"],"SELECT campaign,evidence,status FROM revision"),(wb.create_sheet("Disculpas"),["Búsqueda","Correo","Nombre","Estado","Actualización"],"SELECT campaign,email,name,state,updated FROM apologies"),(wb.create_sheet("Destinatarios"),["Búsqueda","Correo","Nombre","Estado"],"SELECT campaign,email,name,state FROM recipients"),(wb.create_sheet("Auditoría"),["Evento","Detalle","Fecha UTC"],"SELECT event,detail,at FROM audit")]:
            sheet.append(headers)
            for row in db.execute(query):sheet.append([safe_cell(v) for v in row])
            sheet.freeze_panes="A2";sheet.auto_filter.ref=sheet.dimensions
            for col in sheet.columns:
                sheet.column_dimensions[col[0].column_letter].width=min(75,max(18,max(len(str(c.value or "")) for c in col)+2))
        try:
            wb.save(path);log("Exportación Excel");status.set("Excel guardado localmente. Contiene datos privados.")
        except OSError as exc:
            report("Exportación Excel",exc)
            messagebox.showerror("Exportación","No se pudo guardar el archivo. Consulte Centro de errores.")
    bar=ttk.Frame(frame);bar.pack(fill="x",pady=5)
    for label,cmd in [("Captura continua asistida",start),("Detener captura",stop),("Siguiente candidato",next_candidate),("Auditoría",dashboard),("Exportar Excel",export)]:
        ttk.Button(bar,text=label,command=cmd).pack(side="left",padx=3)
