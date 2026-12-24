import os, re, sqlite3, tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import date
from playwright.sync_api import sync_playwright

ROOT = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "CorreosJapon"
ROOT.mkdir(parents=True, exist_ok=True)
from diagnostics import setup, report, install as install_diagnostics
setup(ROOT)
db = sqlite3.connect(ROOT / "registro.sqlite")
db.execute("CREATE TABLE IF NOT EXISTS revision (id INTEGER PRIMARY KEY, campaign TEXT, evidence TEXT, status TEXT, UNIQUE(campaign,evidence))")
db.commit()
pw = context = page = None
root = tk.Tk()
root.title("Correos Japón")
root.geometry("1050x650")
subject = tk.StringVar(value="IMPORTANTE: requisitos pendientes de titulación - Universitario Japón")
start = tk.StringVar(value="2026-12-14")
status = tk.StringVar(value="Sin conexión")
campaign = tk.StringVar()
phase = tk.StringVar(value="Esperando inicio")
metrics = tk.StringVar(value="Detectados: 0 | Por revisar: 0 | Aptos manuales: 0 | Envíos confirmados: 0")
scanning=False
scan_timer=None
scan_round=0
stable_rounds=0
last_count=-1
def connect():
    global pw, context, page
    try:
        if context is None or page is None or page.is_closed():
            if context:
                context.close()
            if pw:
                pw.stop()
            context = page = pw = None
            pw = sync_playwright().start()
            context = pw.chromium.launch_persistent_context(str(ROOT / "edge"), channel="msedge", headless=False, chromium_sandbox=True)
            page = context.pages[0] if context.pages else context.new_page()
            page.goto("https://outlook.cloud.microsoft/mail/")
        status.set("Edge abierto. Inicie sesión y seleccione el buzón correcto.")
    except Exception as exc:
        report("Conexión Outlook",exc)
        status.set("No se pudo abrir Edge. Revise instalación y políticas institucionales.")
def search():
    try:
        date.fromisoformat(start.get())
        if not subject.get().strip() or '"' in subject.get(): raise ValueError()
        if page is None or not page.url.startswith(("https://outlook.cloud.microsoft/", "https://outlook.office.com/")):
            raise RuntimeError()
        query = 'subject:"' + subject.get().strip() + '" sent:>=' + date.fromisoformat(start.get()).strftime("%m/%d/%Y")
        campaign.set(query)
        refresh()
        root.clipboard_clear()
        root.clipboard_append(query)
        status.set("Consulta copiada. En Outlook seleccione Elementos enviados y pegue la búsqueda.")
    except Exception as exc:
        report("Búsqueda",exc)
        status.set("Verifique conexión, asunto y fecha AAAA-MM-DD.")
def capture():
    if page is None or not campaign.get() or subject.get().strip() not in campaign.get():
        status.set("Prepare primero la búsqueda."); return
    try:
        if not page.url.startswith(("https://outlook.cloud.microsoft/", "https://outlook.office.com/")): raise RuntimeError()
        rows = page.locator('[role="option"], [role="row"], [role="listitem"]').all()
        count = 0
        for row in rows:
            if not row.is_visible(): continue
            evidence = " ".join(row.inner_text(timeout=1000).split())
            if subject.get().casefold() not in evidence.casefold(): continue
            db.execute("INSERT OR IGNORE INTO revision(campaign,evidence,status) VALUES(?,?,?)",(campaign.get(),evidence,"Revisión pendiente"))
            count += 1
        db.commit()
        refresh()
        status.set(f"{count} filas visibles coincidentes. Cobertura no verificada.")
        return True
    except Exception as exc:
        report("Captura",exc)
        db.rollback()
        status.set("No se pudo leer la lista. Revise Outlook; no se certifica cobertura.")
        return False
def refresh():
    tree.delete(*tree.get_children())
    for i,e,s in db.execute("SELECT id,evidence,status FROM revision WHERE campaign=? ORDER BY id",(campaign.get(),)):
        tree.insert("", "end", iid=str(i), values=(e,s))
def update_metrics():
    counts=dict(db.execute("SELECT status,count(*) FROM revision WHERE campaign=? GROUP BY status",(campaign.get(),)))
    sent=db.execute("SELECT count(*) FROM apologies WHERE campaign=? AND state='Enviado confirmado manualmente'",(campaign.get(),)).fetchone()[0]
    prepared=db.execute("SELECT count(*) FROM apologies WHERE campaign=? AND state='Preparación iniciada'",(campaign.get(),)).fetchone()[0]
    metrics.set(f"Detectados (filas): {sum(counts.values())}   |   Por revisar: {counts.get('Revisión pendiente',0)}   |   Aptos manuales: {counts.get('Candidato manual',0)}   |   En preparación: {prepared}   |   Enviados confirmados: {sent}")
def heartbeat():
    update_metrics()
    root.after(1000,heartbeat)
def stop_scan():
    global scanning,scan_timer
    scanning=False
    if scan_timer is not None:
        root.after_cancel(scan_timer);scan_timer=None
    progress.stop()
    phase.set("Captura detenida · total definitivo no verificado")
    launch.configure(state="normal")
def scan_step():
    global scan_timer,scan_round,stable_rounds,last_count
    scan_timer=None
    if not scanning:return
    scan_round+=1
    phase.set(f"Escaneando resultados · pasada {scan_round}")
    root.update_idletasks()
    if not capture():
        stop_scan();phase.set("Captura interrumpida · consulte Centro de errores");return
    n=db.execute("SELECT count(*) FROM revision WHERE campaign=?",(campaign.get(),)).fetchone()[0]
    update_metrics()
    stable_rounds=stable_rounds+1 if n==last_count else 0
    last_count=n
    if stable_rounds>=4 or scan_round>=120:
        stop_scan()
        phase.set("Escaneo preliminar terminado · revise cobertura y destinatarios")
        return
    try:
        page.evaluate("""() => {
          const rows=[...document.querySelectorAll('[role=option],[role=row],[role=listitem]')];
          const candidates=new Set();
          for(const row of rows){for(let p=row.parentElement;p;p=p.parentElement){if(p.scrollHeight>p.clientHeight+20 && /auto|scroll/.test(getComputedStyle(p).overflowY)){candidates.add(p);break;}}}
          if(candidates.size===1){const p=[...candidates][0];p.scrollTop+=Math.max(100,p.clientHeight*0.75);}
        }""")
    except Exception as exc:
        report("Desplazamiento de resultados",exc);stop_scan();return
    scan_timer=root.after(1800,scan_step)
def classify(value):
    selected = tree.selection()
    if not selected: return
    if value == "Candidato manual" and not messagebox.askyesno("Verificación", "¿Confirmó destinatario único, envío original, ausencia de respuestas recibidas y enviadas, y ausencia de disculpas o borradores en todas las carpetas pertinentes?"):
        return
    for i in selected:
        db.execute("UPDATE revision SET status=? WHERE id=?",(value,int(i)))
    db.commit(); refresh()
def initiate():
    global scanning,scan_round,stable_rounds,last_count,scan_timer
    if scanning:return
    phase.set("Abriendo Outlook…");root.update_idletasks()
    campaign.set("")
    connect()
    if page is None or page.is_closed():
        phase.set("No se pudo abrir Outlook");return
    phase.set("Preparando búsqueda…");root.update_idletasks()
    search()
    if not campaign.get():
        phase.set("Búsqueda no preparada");return
    try:
        phase.set("Localizando Elementos enviados…");root.update_idletasks()
        sent=page.get_by_text(re.compile(r"^(Elementos enviados|Sent Items)$",re.I)).first
        sent.wait_for(state="visible",timeout=20000)
        sent.click(timeout=5000)
        phase.set("Localizando buscador de Outlook…");root.update_idletasks()
        selectors=['input[placeholder*="Buscar" i]:visible','input[aria-label*="Buscar" i]:visible','input[placeholder*="Search" i]:visible','[role="searchbox"]:visible','[role="combobox"][aria-label*="Buscar" i]:visible','[role="combobox"][aria-label*="Search" i]:visible']
        box=None
        for selector in selectors:
            candidate=page.locator(selector)
            if candidate.count()==1:
                box=candidate.first;break
        if box is None:
            trigger=page.get_by_text("Buscar",exact=True).first
            trigger.click(timeout=5000)
            for selector in selectors:
                candidate=page.locator(selector)
                if candidate.count()==1:
                    box=candidate.first;break
        if box is None:
            raise RuntimeError("Search control unavailable")
        box.click(timeout=5000)
        box.fill(campaign.get(),timeout=5000)
        box.press("Enter",timeout=5000)
        status.set("Búsqueda iniciada. Verifique el alcance de enviados en Outlook.")
        scanning=True;scan_round=0;stable_rounds=0;last_count=-1
        launch.configure(state="disabled");progress.start(15)
        phase.set("Esperando resultados de Outlook…")
        scan_timer=root.after(3500,scan_step)
    except Exception as exc:
        report("Búsqueda automática",exc)
        progress.stop()
        launch.configure(state="normal")
        phase.set("Búsqueda automática no disponible · revise Outlook")
        status.set("Consulta copiada. Inicie sesión, seleccione Enviados y pegue la consulta; luego pulse Capturar.")
def close():
    stop_scan()
    try:
        if context: context.close()
        if pw: pw.stop()
    finally:
        db.close(); root.destroy()
frame = ttk.Frame(root,padding=18); frame.pack(fill="both",expand=True)
ttk.Label(frame,text="Correos Japón",font=("Segoe UI",22,"bold")).pack(anchor="w")
ttk.Label(frame,text="Rectificación de comunicaciones institucionales").pack(anchor="w",pady=8)
ttk.Label(frame,text="Asunto original").pack(anchor="w")
ttk.Entry(frame,textvariable=subject).pack(fill="x")
ttk.Label(frame,text="Desde (AAAA-MM-DD)").pack(anchor="w")
ttk.Entry(frame,textvariable=start).pack(anchor="w")
bar=ttk.Frame(frame); bar.pack(fill="x",pady=12)
launch=ttk.Button(bar,text="Iniciar proceso",command=initiate)
launch.pack(side="left",ipadx=20,ipady=8)
ttk.Button(bar,text="Detener",command=stop_scan).pack(side="left",padx=4)
ttk.Button(bar,text="Capturar",command=capture).pack(side="left",padx=8)
ttk.Label(frame,textvariable=phase,font=("Segoe UI",12,"bold")).pack(anchor="w")
progress=ttk.Progressbar(frame,mode="indeterminate");progress.pack(fill="x",pady=5)
ttk.Label(frame,textvariable=metrics,wraplength=980).pack(anchor="w",pady=8)
tree=ttk.Treeview(frame,columns=("evidence","status"),show="headings",selectmode="browse")
tree.heading("evidence",text="Evidencia visible (no identifica de forma única)")
tree.heading("status",text="Estado")
tree.column("evidence",width=730); tree.column("status",width=230)
tree.pack(fill="both",expand=True)
advanced=ttk.Frame(frame)
actions=ttk.Frame(advanced); actions.pack(fill="x",pady=8)
for value in ["Respondió","Respondimos","Disculpa enviada","Borrador","Candidato manual","Revisión pendiente"]:
    ttk.Button(actions,text=value,command=lambda v=value:classify(v)).pack(side="left",padx=2)
ttk.Label(frame,textvariable=status,wraplength=980).pack(anchor="w")
root.protocol("WM_DELETE_WINDOW",close)
from apologies import install
install(root, advanced, db, tree, campaign, lambda: page, status, refresh)
from audit import install_audit
install_audit(root, advanced, db, tree, campaign, refresh, capture, status)
install_diagnostics(root, advanced, db, lambda: page, status)
def toggle():
    if advanced.winfo_manager(): advanced.pack_forget()
    else: advanced.pack(fill="x")
ttk.Button(frame,text="Herramientas y revisión",command=toggle).pack(anchor="w",pady=8)
heartbeat()
root.mainloop()
