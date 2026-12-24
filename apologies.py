from diagnostics import report
import re
from urllib.parse import urlencode
from tkinter import ttk, messagebox, simpledialog
import tkinter as tk

def install(root, frame, db, tree, campaign, get_page, status, refresh):
    db.execute("""CREATE TABLE IF NOT EXISTS apologies (
        campaign TEXT NOT NULL, email TEXT NOT NULL COLLATE NOCASE,
        name TEXT NOT NULL, state TEXT NOT NULL, updated TEXT DEFAULT CURRENT_TIMESTAMP,
        PRIMARY KEY(campaign,email))""")
    db.execute("CREATE UNIQUE INDEX IF NOT EXISTS unique_apology_email ON apologies(email COLLATE NOCASE)")
    db.commit()
    def prepare():
        selection=tree.selection()
        if len(selection)!=1: return
        row=db.execute("SELECT campaign,status FROM revision WHERE id=?",(int(selection[0]),)).fetchone()
        if not row or row!=(campaign.get(),"Candidato manual"):
            messagebox.showwarning("Bloqueado","Seleccione un candidato revisado manualmente."); return
        email=simpledialog.askstring("Destinatario","Correo exacto del destinatario original:",parent=root)
        if not email: return
        email=email.strip().lower()
        if not re.fullmatch(r"[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+",email):
            messagebox.showerror("Correo","Dirección inválida."); return
        name=simpledialog.askstring("Personalización","Nombre completo verificado:",parent=root)
        if not name or not name.strip(): return
        name=" ".join(name.split())
        if db.execute("SELECT 1 FROM apologies WHERE email=?",(email,)).fetchone():
            messagebox.showwarning("Duplicado","Ya existe un registro para esta dirección. Revise el historial."); return
        body=f"Estimado/a {name}:\n\nReciba un cordial saludo.\n\nLe solicitamos disculpas por el correo enviado anteriormente, el cual se generó debido a un error en el sistema. Por favor, haga caso omiso de dicha comunicación.\n\nAgradecemos su comprensión y lamentamos los inconvenientes ocasionados.\n\nSaludos cordiales,\nMgs. Jefferson Villarreal\nDepartamento de Titulación\nUniversitario Japón"
        if not messagebox.askyesno("Vista previa",f"Para: {email}\n\n{body}\n\n¿Verificó nuevamente que no hay respuestas, disculpas ni borradores y que el buzón es correcto?"):
            return
        page=get_page()
        if page is None or not page.url.startswith(("https://outlook.cloud.microsoft/","https://outlook.office.com/")):
            messagebox.showerror("Outlook","Abra la sesión institucional primero."); return
        try:
            db.execute("INSERT INTO apologies(campaign,email,name,state) VALUES(?,?,?,?)",(campaign.get(),email,name,"Preparación iniciada"))
            db.execute("UPDATE revision SET status=? WHERE id=?",("Disculpa en preparación",int(selection[0])))
            db.commit()
        except Exception as exc:
            report("Reserva de destinatario",exc)
            db.rollback()
            messagebox.showwarning("Bloqueado","No se pudo reservar el destinatario; revise el historial.")
            return
        refresh()
        try:
            page.context.new_page().goto("https://outlook.office.com/mail/deeplink/compose?"+urlencode({"to":email,"subject":"Rectificación del correo anterior – Universitario Japón","body":body}))
            status.set("Redacción solicitada. Compruebe cuenta, destinatario y texto en Outlook. Envíe manualmente.")
        except Exception as exc:
            report("Apertura de redacción",exc)
            status.set("No se confirmó apertura. Registro bloqueado para evitar duplicados; revise Outlook.")
    def history():
        win=tk.Toplevel(root); win.title("Historial local"); win.geometry("850x400")
        t=ttk.Treeview(win,columns=("email","name","state","updated"),show="headings")
        for col in ("email","name","state","updated"): t.heading(col,text=col)
        t.pack(fill="both",expand=True)
        def load():
            t.delete(*t.get_children())
            for i,r in enumerate(db.execute("SELECT campaign,email,name,state,updated FROM apologies ORDER BY updated DESC")):
                t.insert("","end",iid=str(i),values=r[1:],tags=(r[0],))
        def mark():
            sel=t.selection()
            if len(sel)!=1:return
            item=t.item(sel[0]); email=item["values"][0]; camp=item["tags"][0]
            if messagebox.askyesno("Confirmación manual","¿Comprobó el mensaje exacto en Elementos enviados?",parent=win):
                db.execute("UPDATE apologies SET state='Enviado confirmado manualmente',updated=CURRENT_TIMESTAMP WHERE campaign=? AND email=?",(camp,email));db.commit();load()
        ttk.Button(win,text="Confirmar envío verificado",command=mark).pack(pady=6)
        load()
    bar=ttk.Frame(frame);bar.pack(fill="x",pady=5)
    ttk.Button(bar,text="Preparar disculpa individual",command=prepare).pack(side="left",padx=4)
    ttk.Button(bar,text="Historial de disculpas",command=history).pack(side="left",padx=4)
