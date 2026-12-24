import os, re, sqlite3, time, tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import date
from playwright.sync_api import sync_playwright

ROOT = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "CorreosJapon"
ROOT.mkdir(parents=True, exist_ok=True)
from diagnostics import setup, report, logger, install as install_diagnostics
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
start_deadline=0
start_query=""
OUTLOOK=("https://outlook.cloud.microsoft/","https://outlook.office.com/","https://outlook.office365.com/")
def live_page():
    """Devuelve la pestaña de Outlook con su estado al día, o None.

    Playwright síncrono solo procesa los eventos de Edge mientras se ejecuta una
    llamada suya. Sin esta espera breve, page.url y page.is_closed() conservan el
    valor anterior al inicio de sesión manual."""
    global page
    if context is None: return None
    try:
        pages=[p for p in context.pages if not p.is_closed()]
        if not pages: return None
        pages[0].wait_for_timeout(50)
        pages=[p for p in context.pages if not p.is_closed()]
    except Exception:
        return None
    if page not in pages:
        page=pages[0] if pages else None
    if page is not None and not page.url.startswith(OUTLOOK):
        for p in pages:
            if p.url.startswith(OUTLOOK) and "/deeplink/" not in p.url:
                page=p;break
    return page
def connect():
    global pw, context, page
    try:
        if live_page() is None:
            for release in (context and context.close, pw and pw.stop):
                try:
                    if release: release()
                except Exception as exc:
                    report("Cierre de sesión anterior",exc)
            context = page = pw = None
            pw = sync_playwright().start()
            context = pw.chromium.launch_persistent_context(str(ROOT / "edge"), channel="msedge", headless=False, chromium_sandbox=True)
            page = context.pages[0] if context.pages else context.new_page()
        if page.url.startswith(("about:","chrome-error:","edge:")):
            page.goto("https://outlook.cloud.microsoft/mail/",wait_until="commit",timeout=15000)
        status.set("Edge abierto. Inicie sesión y seleccione el buzón correcto.")
    except Exception as exc:
        report("Conexión Outlook",exc)
        status.set("No se pudo abrir Edge. Revise instalación y políticas institucionales.")
def search():
    try:
        date.fromisoformat(start.get())
        if not subject.get().strip() or '"' in subject.get(): raise ValueError()
        if live_page() is None or not page.url.startswith(OUTLOOK):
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
    if live_page() is None or not campaign.get() or subject.get().strip() not in campaign.get():
        status.set("Prepare primero la búsqueda."); return
    try:
        if not page.url.startswith(OUTLOOK): raise RuntimeError()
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
SEARCH=['#topSearchInput','input[placeholder*="Buscar" i]','input[aria-label*="Buscar" i]','input[placeholder*="Search" i]','input[aria-label*="Search" i]','[role="searchbox"]','[role="combobox"][aria-label*="Buscar" i]','[role="combobox"][aria-label*="Search" i]']
def later(ms,step):
    global scan_timer
    scan_timer=root.after(ms,step)
def fail_start(operation,exc,text):
    report(operation,exc)
    stop_scan()
    phase.set("Búsqueda automática no disponible · revise Outlook")
    status.set(text)
def log_controls():
    # Solo atributos de los controles; nunca valores escritos ni texto de correos.
    try:
        found=page.evaluate("""() => [...document.querySelectorAll('input,[role=searchbox],[role=combobox]')].slice(0,15).map(e =>
          [e.tagName,e.id,e.getAttribute('role'),e.getAttribute('aria-label'),e.getAttribute('placeholder'),e.offsetParent!==null].map(v=>String(v).slice(0,60)).join(' ; '))""")
        logger.info("Controles candidatos | %d",len(found))
        for item in found: logger.info("Control | %s",re.sub(r"\S+@\S+","[correo]",item))
    except Exception as exc:
        report("Inspección de controles",exc)
def initiate():
    global scanning,scan_round,stable_rounds,last_count,start_deadline
    if scanning:return
    phase.set("Abriendo Outlook…");root.update_idletasks()
    campaign.set("")
    connect()
    if live_page() is None:
        phase.set("No se pudo abrir Outlook");return
    if page.url.startswith(("about:","chrome-error:","edge:")):
        phase.set("Outlook no cargó · revise la conexión y reintente");return
    scanning=True;scan_round=0;stable_rounds=0;last_count=-1
    start_deadline=time.monotonic()+300
    launch.configure(state="disabled");progress.start(15)
    later(100,wait_login)
def wait_login():
    global start_deadline
    if not scanning:return
    if live_page() is None:
        stop_scan();phase.set("Edge se cerró · pulse Iniciar proceso");return
    if page.url.startswith(OUTLOOK):
        search()
        if not campaign.get():
            stop_scan();phase.set("Búsqueda no preparada");return
        start_deadline=time.monotonic()+60
        later(100,open_sent);return
    if time.monotonic()>start_deadline:
        stop_scan();phase.set("Tiempo de inicio de sesión agotado");return
    phase.set("Esperando inicio de sesión en Edge…")
    status.set("Inicie sesión en la ventana de Edge. El proceso continuará solo.")
    later(700,wait_login)
def open_sent():
    global start_deadline
    if not scanning:return
    phase.set("Localizando Elementos enviados…")
    try:
        if live_page() is None: raise RuntimeError("Edge closed")
        if not page.url.startswith(OUTLOOK):
            campaign.set("");start_deadline=time.monotonic()+300
            later(300,wait_login);return
        sent=page.get_by_text(re.compile(r"^\s*(Elementos enviados|Sent Items)\s*$",re.I)).filter(visible=True)
        if sent.count()==0:
            if time.monotonic()>start_deadline: raise RuntimeError("Sent folder unavailable")
            later(500,open_sent);return
        sent.first.click(timeout=3000)
        start_deadline=time.monotonic()+20
        later(500,find_box)
    except Exception as exc:
        fail_start("Elementos enviados",exc,"No se encontró Elementos enviados. Muestre el panel de carpetas en Outlook y reintente.")
def find_box():
    if not scanning:return
    phase.set("Localizando buscador de Outlook…")
    try:
        if live_page() is None: raise RuntimeError("Edge closed")
        for selector in SEARCH:
            box=page.locator(selector).filter(visible=True)
            if box.count():
                box=box.first
                box.click(timeout=3000)
                box.fill(campaign.get(),timeout=3000)
                box.press("Enter",timeout=3000)
                status.set("Búsqueda iniciada. Verifique el alcance de enviados en Outlook.")
                phase.set("Esperando resultados de Outlook…")
                later(3500,scan_step);return
        if time.monotonic()>start_deadline: raise RuntimeError("Search control unavailable")
        trigger=page.get_by_text(re.compile(r"^\s*(Buscar|Search)\s*$",re.I)).filter(visible=True)
        if trigger.count(): trigger.first.click(timeout=2000)
        later(500,find_box)
    except Exception as exc:
        log_controls()
        fail_start("Buscador",exc,"No se encontró el buscador. Pegue la consulta copiada en Outlook y pulse Capturar.")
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
install(root, advanced, db, tree, campaign, live_page, status, refresh)
from audit import install_audit
install_audit(root, advanced, db, tree, campaign, refresh, capture, status)
install_diagnostics(root, advanced, db, live_page, status)
def toggle():
    if advanced.winfo_manager(): advanced.pack_forget()
    else: advanced.pack(fill="x")
ttk.Button(frame,text="Herramientas y revisión",command=toggle).pack(anchor="w",pady=8)
heartbeat()
root.mainloop()
