"""Lee los destinatarios reales de los correos enviados y envía las rectificaciones.

Regla general: ante cualquier duda no se envía. Los datos se toman de las respuestas
que Outlook Web ya descarga para mostrar cada conversación en la sesión del usuario."""
import json, re, time, unicodedata
from collections import deque
from urllib.parse import unquote, urlsplit
import tkinter as tk
from tkinter import ttk, messagebox
import diagnostics
from diagnostics import report, logger

CUERPO=("Estimado/a {name}:",
 "Le pedimos disculpas: el correo anterior se envió por un error del sistema. Por favor, no lo tome en cuenta.",
 "Saludos cordiales,\nMgs. Jefferson Villarreal\nDepartamento de Titulación\nUniversitario Japón")
APTO="Apto"
VIGENCIA=24*3600     # vigencia de la lista; las respuestas se comprueban otra vez antes de cada envío
PAUSA=6000           # ms entre envíos
SALUDO=re.compile(r"(estimad|hola\b|buen[oa]s?\b|senor|srta|querid|reciba|saludos)")
EMAIL=re.compile(r"[^\s@,;<>\"']+@[^\s@,;<>\"']+\.[^\s@,;<>\"']+")

def plain(text):
    text=unicodedata.normalize("NFKD",str(text or "")).casefold()
    return " ".join("".join(c for c in text if not unicodedata.combining(c)).split())
def same_id(value): return str(value or "").replace("-","/").replace("_","+")

class Network:
    """Guarda peticiones terminadas; se leen después, fuera del manejador."""
    def __init__(self):
        self.pending=deque(maxlen=3000);self.conversations={};self.sent=[];self.shapes=set();self.actions=deque(maxlen=12)
    def attach(self,context):
        self.pending.clear();self.conversations.clear();self.sent.clear()
        context.on("requestfinished",self._finished)
    def _finished(self,request):
        if re.search(r"service\.svc|graphql|/gql",request.url,re.I): self.pending.append(request)
    def process(self):
        while self.pending:
            request=self.pending.popleft()
            try:
                action=re.search(r"action=(\w+)",request.url)
                action=action.group(1) if action else urlsplit(request.url).path.rsplit("/",1)[-1]
                self.actions.append(action)
                payload=(request.post_data or "")+unquote(request.headers.get("x-owa-urlpostdata",""))
                sending=action=="SendItem" or "SendAndSaveCopy" in payload or "SendOnly" in payload
                if not sending and not re.search(r"Conversation|GetItem|graphql|gql",action,re.I): continue
                response=request.response()
                data=json.loads(response.text()) if response else None
                if sending:
                    text=json.dumps(data)
                    self.sent.append({"ok":response.ok and '"NoError"' in text and '"Error"' not in text,"to":recipients_in(payload)})
                found=self._walk(data)
                if (sending or not found) and (action,bool(found)) not in self.shapes:
                    self.shapes.add((action,bool(found)))
                    logger.info("Estructura | %s | %s",action,shape(data))
            except Exception as exc:
                report("Lectura de datos de Outlook",exc)
    def _walk(self,node):
        found=False;stack=[node]
        while stack:
            n=stack.pop()
            if isinstance(n,list): stack.extend(n)
            elif isinstance(n,dict):
                nodes=n.get("ConversationNodes")
                cid=n.get("ConversationId")
                cid=cid.get("Id") if isinstance(cid,dict) else cid
                if isinstance(nodes,list) and cid:
                    items=[i for x in nodes if isinstance(x,dict) for i in (x.get("Items") or []) if isinstance(i,dict)]
                    if items and all("ToRecipients" in i or "From" in i or "Sender" in i for i in items):
                        self.conversations[same_id(cid)]=items;found=True;continue
                stack.extend(n.values())
        return found

def shape(node,depth=0):
    """Solo nombres de campos, nunca valores."""
    if depth>7: return "…"
    if isinstance(node,dict): return "{"+",".join(str(k)[:30]+(":"+shape(v,depth+1) if isinstance(v,(dict,list)) else "") for k,v in list(node.items())[:25] if not EMAIL.search(str(k)))+"}"
    if isinstance(node,list): return "["+(shape(node[0],depth+1) if node else "")+"]"
    return ""
def recipients_in(payload):
    try: data=json.loads(payload)
    except ValueError: return set()
    out=set();stack=[data]
    while stack:
        n=stack.pop()
        if isinstance(n,list): stack.extend(n)
        elif isinstance(n,dict):
            for k,v in n.items():
                # Solo la dirección real: otros campos (SIP, nombre) repiten la misma persona con otro texto.
                if k in("ToRecipients","CcRecipients","BccRecipients"): out.update(filter(None,(address(x)[0] for x in v or [])))
                else: stack.append(v)
    return out
def address(value):
    if isinstance(value,dict):
        value=value.get("Mailbox",value)
        mail=str(value.get("EmailAddress") or "").strip().lower()
        return (mail if EMAIL.fullmatch(mail) else ""),str(value.get("Name") or "")
    return "",""
def full_name(texts,display,mail):
    """Nombre completo con que empieza el mensaje; debe concordar con el destinatario."""
    local=plain(mail.split("@")[0]);known=set(plain(display).split())
    for text in texts:
        m=re.match(r"\s*(?:.{0,25}?\d{1,2}[:/]\d{2}(?:/\d{2,4})?\s+(?:[ap]\.?\s?m\.?\s+)?)?([^\W\d_][^\d.,;:…@]{4,80}?)\s*(?:\.|…|,|\n)",text or "")
        if not m: continue
        name=" ".join(m.group(1).split());words=[w for w in plain(name).split() if len(w)>2]
        if SALUDO.match(plain(name)): continue
        if len(words)>=2 and any(w in known or (len(w)>3 and w in local) for w in words): return name
    return ""
def assess(items,subject,since,row_tail):
    """Devuelve (cuenta remitente, [(correo, nombre, estado, id del mensaje)]) de una conversación."""
    want=plain(subject);originals=[]
    for i in items:
        if plain(i.get("Subject"))==want and not i.get("IsDraft") and str(i.get("DateTimeSent") or i.get("DateTimeReceived") or "")[:10]>=since: originals.append(i)
    if not originals: return "",[]
    owners={address(i.get("From") or i.get("Sender"))[0] for i in originals}
    if len(owners)!=1 or "" in owners: return "",[("","","Remitente no identificado","")]
    own=owners.pop();out={}
    targets={address(r)[0] for i in originals for r in i.get("ToRecipients") or []}
    for item in originals:
        to=[address(r) for r in item.get("ToRecipients") or []]
        if len(to)!=1 or not to[0][0] or item.get("CcRecipients") or item.get("BccRecipients"):
            for mail,display in to: out[mail or "?"+display]=(mail,display,"Destinatario ambiguo","")
            continue
        mail,display=to[0];state=APTO
        body=item.get("UniqueBody") or item.get("NormalizedBody") or {}
        body=re.sub(r"<[^>]+>"," ",str(body.get("Value") or "")) if isinstance(body,dict) else ""
        name=full_name([item.get("Preview"),row_tail,body],display,mail)
        for other in items:
            if other in originals: continue
            sender=address(other.get("From") or other.get("Sender"))[0]
            if other.get("IsDraft"): state="Borrador pendiente"
            elif re.match(r"(postmaster|mailer-daemon|microsoftexchange)",sender): state="No entregado"
            elif sender==own:
                if len(targets)==1 or mail in {address(r)[0] for r in other.get("ToRecipients") or []}: state="Respondimos"
            elif sender==mail or len(targets)==1: state="Respondió"
            elif sender not in targets: state="Revisar conversación"
            if state!=APTO: break
        ref=item.get("ItemId");ref=str(ref.get("Id") or "") if isinstance(ref,dict) else ""
        if state==APTO and not ref: state="Mensaje sin identificador"
        if mail==own: state="Es la propia cuenta"
        elif state==APTO and not name: state="Revisar nombre"
        out[mail]=(mail,name or display,state,ref)
    return own,list(out.values())

SEND=r"^\s*(Enviar|Send)\b(?!.*(opciones|options|más tarde|later|coment|feedback|todos modos|anyway))"
EDITOR='[contenteditable="true"][aria-label*="Cuerpo" i],[contenteditable="true"][aria-label*="Message body" i],[contenteditable="true"][id^="editorParent"],[id^="editorParent"] [contenteditable="true"]'
# "to": contenido del campo Para. "area": resto de la zona de redacción si ese campo no se reconoce.
RECIPIENT="""(sel) => {const read=e=>[e.innerText||'',e.value||'',...[...e.querySelectorAll('[aria-label],[title]')].map(x=>(x.getAttribute('aria-label')||'')+' '+(x.getAttribute('title')||''))].join(' ');
 const vis=e=>e.offsetParent!==null;const ed=[...document.querySelectorAll(sel)].find(vis);
 const to=[...document.querySelectorAll('[contenteditable=true],input,[role=textbox],[role=combobox]')].filter(e=>vis(e)&&/^(para|to)\\b/i.test(e.getAttribute('aria-label')||'')).map(read).join(' ').trim();
 let area='';for(let p=ed&&ed.parentElement;p;p=p.parentElement){if([...p.querySelectorAll('button,[role=button],[role=menuitem]')].some(b=>vis(b)&&/^\\s*(enviar|send)\\b/i.test(b.getAttribute('aria-label')||b.innerText||''))){area=read(p).split(ed.innerText).join(' ');break}}
 return {to,area}}"""
# Estado de las imágenes de la redacción (firma): cargadas, y sus direcciones para ver si aún cambian.
IMAGES="""(sel) => {const ed=[...document.querySelectorAll(sel)].find(e=>e.offsetParent!==null);if(!ed)return {ready:false,key:''};
 const im=[...ed.querySelectorAll('img')];let area=ed;for(let p=ed.parentElement;p;p=p.parentElement){if([...p.querySelectorAll('button,[role=button]')].some(b=>/^\\s*(enviar|send)\\b/i.test(b.getAttribute('aria-label')||b.innerText||''))){area=p;break}}
 const busy=[...area.querySelectorAll('[role=progressbar],[aria-busy=true]')].some(e=>e.offsetParent!==null);
 return {ready:!busy&&im.every(i=>i.complete&&i.naturalWidth>0),key:im.length+'|'+im.map(i=>i.src.length+i.src.slice(-40)).join('|')}}"""
NOTICE="""() => [...document.querySelectorAll('[role=dialog],[role=alertdialog]')].filter(e=>(e.offsetParent!==null||getComputedStyle(e).position==='fixed')&&e.innerText.trim()&&!e.querySelector('[contenteditable=true]')).map(e=>e.innerText.trim())"""
PANE="""() => {let out='';const w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);
 while(w.nextNode()){const p=w.currentNode.parentElement;if(p&&!p.closest('[role=option],[role=row],[role=listitem],[role=listbox],script,style')&&p.offsetParent!==null)out+=w.currentNode.data+' '}return out}"""
ROWS="""() => [...document.querySelectorAll('[role=option],[role=row],[role=listitem]')].filter(e=>e.offsetParent!==null)
 .map((e,i)=>{const c=e.matches('[data-convid]')?e:e.querySelector('[data-convid]');return {conv:c?c.getAttribute('data-convid'):'',text:e.innerText||''}}).filter(r=>r.text)"""
SCROLL="""() => {const s=new Map();for(const r of document.querySelectorAll('[role=option],[role=row],[role=listitem]')){if(r.offsetParent===null)continue;
 for(let p=r.parentElement;p;p=p.parentElement){if(p.scrollHeight>p.clientHeight+20&&/auto|scroll/.test(getComputedStyle(p).overflowY)){s.set(p,(s.get(p)||0)+1);break}}}
 if(!s.size)return true;const p=[...s].sort((a,b)=>b[1]-a[1])[0][0];const end=p.scrollTop+p.clientHeight>=p.scrollHeight-5;p.scrollTop+=Math.max(100,p.clientHeight*0.7);return end}"""

PASOS=(("mostrar el mensaje","Abrir el mensaje original"),("encontrar el botón Responder","Encontrar el botón Responder"),
 ("abrir la respuesta","Abrir la respuesta"),("escribir el texto","Escribir la disculpa"),("comprobar el texto","Comprobar el texto"),
 ("comprobar el destinatario","Comprobar el destinatario"),("cargar la imagen de la firma","Esperar la imagen de la firma"),
 ("cerrar el aviso de Outlook","Pulsar Enviar"),("confirmar el envío","Recibir la confirmación de Outlook"))
AYUDA={"mostrar el mensaje":"Outlook no mostró el mensaje. Revise la conexión y que no haya otra redacción abierta en Edge.",
 "encontrar el botón Responder":"No apareció el botón Responder. Agrande la ventana de Edge.",
 "abrir la respuesta":"Outlook no abrió la redacción a tiempo.","escribir el texto":"No se pudo escribir en la respuesta. No use la ventana de Edge durante el proceso.",
 "comprobar el texto":"El texto escrito no quedó igual al previsto.","comprobar el destinatario":"El campo Para no mostró al estudiante esperado.",
 "cargar la imagen de la firma":"La imagen de la firma no terminó de cargar.","cerrar el aviso de Outlook":"Outlook mostró un aviso y no dejó enviar.",
 "confirmar el envío":"Se pulsó Enviar, pero Outlook no confirmó. Mire si Edge muestra algún mensaje."}

class Rectificacion:
    def __init__(self,root,parent,db,campaign,subject,start,live_page,search_box,net,status,phase,busy,connect):
        self.__dict__.update(root=root,db=db,campaign=campaign,subject=subject,start=start,live_page=live_page,search_box=search_box,net=net,status=status,phase=phase,busy=busy,connect=connect)
        self.job=self.timer=self.window=None;self.stage="";self.notice=None;self.clicked=False
        db.execute("CREATE TABLE IF NOT EXISTS recipients(campaign TEXT,email TEXT COLLATE NOCASE,name TEXT,state TEXT,checked REAL,item TEXT,PRIMARY KEY(campaign,email))")
        db.execute("CREATE TABLE IF NOT EXISTS reads(campaign TEXT PRIMARY KEY,own TEXT,seen INTEGER,unread INTEGER,complete INTEGER,tested INTEGER DEFAULT 0,finished REAL)")
        db.commit()
        bar=ttk.Frame(parent);bar.pack(fill="x",pady=6)
        for label,cmd in (("Enviar a todos los aptos",self.send),("Revisar una antes (opcional)",self.test),("Excluir seleccionado",self.exclude)):
            ttk.Button(bar,text=label,command=cmd).pack(side="left",padx=3)
        self.tree=ttk.Treeview(parent,columns=("email","name","state"),show="headings",selectmode="extended")
        for col,text,width in (("email","Correo",330),("name","Nombre",360),("state","Estado",260)):
            self.tree.heading(col,text=text);self.tree.column(col,width=width)
        self.tree.pack(fill="both",expand=True)
        for camp,mail,name in db.execute("SELECT campaign,email,name FROM recipients WHERE state=?",(APTO,)).fetchall():
            if SALUDO.match(plain(name)): db.execute("UPDATE recipients SET state='Revisar nombre' WHERE campaign=? AND email=?",(camp,mail))
        db.commit()
        # Reutiliza una lectura completa y vigente al volver a abrir la aplicación.
        last=db.execute("SELECT campaign FROM reads WHERE complete=1 AND finished>? ORDER BY finished DESC LIMIT 1",(time.time()-VIGENCIA,)).fetchone()
        if last:
            campaign.set(last[0]);self.refresh()
            if self.queue(): phase.set("Lectura anterior vigente · aún no termina el envío");status.set("Pulse Iniciar proceso para enviar las respuestas pendientes.")
    # --- ejecución por pasos: cada yield devuelve el control a la ventana
    def run(self,job,title):
        if self.job: return
        self.job=job;self.busy(True);self.phase.set(title);self._step()
    def _step(self):
        self.timer=None
        try: wait=next(self.job)
        except StopIteration: self._end();return
        except Exception as exc:
            report("Rectificación",exc);self._end()
            self.phase.set("Proceso interrumpido · consulte Centro de errores");self.problem("Se produjo un error inesperado o se cerró Edge ("+type(exc).__name__+").");return
        self.timer=self.root.after(wait,self._step)
    def _end(self): self.job=None;self.busy(False);self.refresh()
    def stop(self):
        if self.timer is not None: self.root.after_cancel(self.timer);self.timer=None
        if self.job: job=self.job;self._end();job.close();self.refresh()
    def page(self):
        page=self.live_page()
        if page is None: raise RuntimeError("Edge closed")
        self.net.process();return page
    # --- datos
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        q="SELECT r.email,r.name,COALESCE(a.state,r.state) FROM recipients r LEFT JOIN apologies a ON a.email=r.email WHERE r.campaign=? ORDER BY COALESCE(a.state,'')<>'Envío incierto',r.rowid"
        for n,row in enumerate(self.db.execute(q,(self.campaign.get(),))): self.tree.insert("","end",iid=str(n),values=row)
    def queue(self):
        return self.db.execute("SELECT email,name,item FROM recipients r WHERE campaign=? AND state=? AND checked>? AND NOT EXISTS(SELECT 1 FROM apologies a WHERE a.email=r.email) ORDER BY rowid",(self.campaign.get(),APTO,time.time()-VIGENCIA)).fetchall()
    def info(self): return self.db.execute("SELECT own,seen,unread,complete,tested FROM reads WHERE campaign=?",(self.campaign.get(),)).fetchone()
    def summary(self):
        camp=self.campaign.get();one=lambda q,*a:self.db.execute(q,a).fetchone()[0]
        total=one("SELECT count(*) FROM recipients WHERE campaign=?",camp);apt=one("SELECT count(*) FROM recipients WHERE campaign=? AND state=?",camp,APTO)
        join="SELECT count(*) FROM recipients r JOIN apologies a ON a.email=r.email WHERE r.campaign=? AND a.state "
        sent=one(join+"LIKE 'Enviado%'",camp);doubt=one(join+"NOT LIKE 'Enviado%'",camp)
        return f"Destinatarios: {total}   |   Aptos: {apt}   |   Excluidos o por revisar: {total-apt}   |   Enviados: {sent}   |   Pendientes: {len(self.queue())}   |   Inciertos: {doubt}"
    def exclude(self):
        if self.job: return
        for i in self.tree.selection(): self.db.execute("UPDATE recipients SET state='Excluido manualmente' WHERE campaign=? AND email=?",(self.campaign.get(),self.tree.set(i,"email")))
        self.db.commit();self.refresh()
    # --- lectura
    def read(self): self.run(self._read(),"Leyendo destinatarios…")
    def _conversations(self,subject,result,wanted=None):
        """Abre cada conversación de la lista y entrega (texto de la fila, mensajes).

        Con wanted (filtro por texto de la fila) siempre pulsa el mensaje para dejarlo abierto."""
        want=plain(subject);done=set();still=0
        while True:
            page=self.page();target=None
            for row in page.evaluate(ROWS):
                text=" ".join(row["text"].split());key=row["conv"] or text
                if want in plain(text) and key not in done and (wanted is None or wanted(plain(text))): target=(row["conv"],text,key);break
            if target is None:
                still=still+1 if page.evaluate(SCROLL) else 0
                if still>=5: result["complete"]=1;return
                yield 700;continue
            still=0;conv,text,key=target;done.add(key);result["seen"]+=1
            items=None
            if conv:
                items=self.net.conversations.get(same_id(conv))
                if items is None or wanted:
                    try: page.locator('[data-convid="'+conv.replace('\\','\\\\').replace('"','\\"')+'"]').first.click(timeout=2500,position={"x":90,"y":12})
                    except Exception as exc:
                        report("Abrir mensaje",exc)
                        if wanted: yield text,None;continue
                    for _ in range(24):
                        yield 250
                        self.page();items=self.net.conversations.get(same_id(conv))
                        if items is not None: break
            if items is None:
                result["unread"]+=1
                if result["unread"]==result["seen"]>=4:
                    logger.error("Lectura | sin datos de conversación | identificador en filas: %s",bool(conv))
                    result["blocked"]=1;return
            yield text,items
            if wanted: self.root.update_idletasks()
    def _drive(self,subject,result,handle):
        for value in self._conversations(subject,result):
            if isinstance(value,tuple): handle(*value);yield 60
            else: yield value
    def _read(self):
        camp=self.campaign.get();subject=self.subject.get().strip();since=self.start.get();owners=set()
        result=dict(seen=0,unread=0,complete=0,blocked=0)
        self.db.execute("INSERT INTO reads(campaign,complete) VALUES(?,0) ON CONFLICT(campaign) DO UPDATE SET complete=0",(camp,));self.db.commit()
        def original(text,items):
            if items is None: return
            low=text.casefold();at=low.find(subject.casefold())
            own,people=assess(items,subject,since,text[at+len(subject):] if at>=0 else "")
            if own: owners.add(own)
            for mail,name,state,ref in people:
                if not mail: result["unread"]+=1;continue
                old=self.db.execute("SELECT state,checked FROM recipients WHERE campaign=? AND email=?",(camp,mail)).fetchone()
                # Una exclusión manual o una detectada en esta misma lectura prevalece sobre "Apto".
                if old and (old[0]=="Excluido manualmente" or (state==APTO and old[0]!=APTO and old[1]>=began)): state=old[0]
                self.db.execute("INSERT INTO recipients VALUES(?,?,?,?,?,?) ON CONFLICT(campaign,email) DO UPDATE SET name=excluded.name,state=excluded.state,checked=excluded.checked,item=excluded.item",(camp,mail,name,state,time.time(),ref))
            self.db.commit()
            self.phase.set(f"Leyendo destinatarios · {result['seen']} conversaciones")
            if result["seen"]%10==1: self.refresh()
        began=time.time()
        yield from self._drive(subject,result,original)
        if result["blocked"]:
            self.phase.set("No se pudieron leer los destinatarios · envíe errores.log");self.status.set("La lista aparece, pero Outlook no entregó los datos esperados. No se envió nada.");self.problem("La lista de mensajes aparece, pero Outlook no entregó los destinatarios.",0);return
        # Disculpas ya enviadas por otra vía
        self.phase.set("Buscando disculpas ya enviadas…")
        box=self.search_box(self.page())
        prior=dict(seen=0,unread=0,complete=0,blocked=0);found=set()
        if box is None: prior["unread"]=1
        else:
            box.click(timeout=3000);box.fill('subject:"Rectificación del correo anterior"',timeout=3000);box.press("Enter",timeout=3000)
            yield 5000
            def previous(text,items):
                for i in items or []:
                    for r in i.get("ToRecipients") or []: found.add(address(r)[0])
            yield from self._drive("Rectificación del correo anterior",prior,previous)
        for mail in found: self.db.execute("UPDATE recipients SET state='Disculpa previa' WHERE campaign=? AND email=? AND state=?",(camp,mail,APTO))
        ok=int(result["complete"] and prior["complete"] and not prior["unread"] and len(owners)==1)
        self.db.execute("UPDATE reads SET own=?,seen=?,unread=?,complete=?,finished=? WHERE campaign=?",(next(iter(owners)) if len(owners)==1 else "",result["seen"],result["unread"],ok,time.time(),camp))
        self.db.commit()
        self.phase.set("Lectura terminada · todavía no se ha enviado nada" if ok else "Lectura incompleta · envío bloqueado")
        self.status.set(f"{result['seen']} conversaciones; {result['unread']} sin leer. Cuenta: {', '.join(owners) or 'no identificada'}.")
        if not ok: self.problem(f"La lectura no quedó completa: {result['unread']} de {result['seen']} conversaciones sin leer. Por seguridad no se envía.",0)
        people=self.queue() if ok else []
        if people:
            if self.approve(self.info(),people): yield from self._send(people)
            else: self.status.set("No se envió nada. Pulse «Enviar a todos los aptos» cuando quiera continuar.")
    # --- envío
    def ready(self):
        info=self.info()
        if self.job: return None
        if not info or not info[3] or not info[0]:
            messagebox.showwarning("Envío bloqueado","Primero pulse Iniciar proceso y espere a que la lectura termine completa.");return None
        return info
    def people(self):
        people=self.queue()
        if not people: messagebox.showinfo("Sin pendientes","No hay aptos pendientes. Si la lectura tiene más de 24 horas, pulse Iniciar proceso para repetirla.")
        return people
    def test(self):
        if not self.ready(): return
        people=self.people()
        if people and messagebox.askyesno("Primera respuesta",f"Se redactará en Edge la respuesta para:\n\n{people[0][0]}\n\nNo se enviará hasta que usted la revise y lo confirme. ¿Continuar?"): self.run(self._send(people[:1],True),"Preparando la primera respuesta…")
    def send(self):
        """Una sola confirmación; después responde a todos los aptos sin intervención."""
        info=self.ready()
        people=self.people() if info else None
        if people and self.approve(info,people): self.run(self._send(people),"Enviando respuestas…")
    def approve(self,info,people):
        extra=f"\nNo incluye {info[2]} conversación(es) que no se pudieron leer." if info[2] else ""
        text="\n\n".join(CUERPO).format(name="[Nombre]")
        return messagebox.askyesno("Confirmar envío automático",f"Se responderá a {len(people)} estudiantes desde:\n{info[0]}\n{extra}\n\n{text}\n\nNo se puede deshacer. ¿Enviar todas?",icon="warning",parent=self.root)
    def resume(self):
        """Al pulsar Iniciar: continúa con una lectura vigente. True si ya no hay que leer."""
        info=self.info()
        if not info or not info[3] or not info[0]: return False
        n=len(self.queue())
        if not n: return False
        answer=messagebox.askyesnocancel("Lectura vigente",f"Hay {n} estudiantes pendientes ya verificados.\n\nSí: enviarles la respuesta ahora.\nNo: volver a leer Outlook desde el principio.",parent=self.root)
        if answer: self.send()
        return answer is not False
    def problem(self,reason,sent=None,person="",uncertain=False,steps=False):
        """Ventana «Llegué hasta aquí y no pude seguir». No detiene la aplicación."""
        lines=["LLEGUÉ HASTA AQUÍ Y NO PUDE SEGUIR",""]
        if steps:
            keys=[k for k,_ in PASOS];at=keys.index(self.stage) if self.stage in keys else 0
            for n,(_,label) in enumerate(PASOS[:at+1]): lines.append(("✔  " if n<at else "✖  ")+label+("" if n<at else "   ← aquí me detuve"))
            lines.append("")
        lines+=["Qué pasó: "+reason]
        if self.notice: lines.append("Aviso de Outlook: "+self.notice)
        if sent is not None: lines+=["",f"Enviados y confirmados en esta ejecución: {sent}"]
        if steps: lines.append("Este correo: "+("NO SE SABE si salió. Compruébelo en Elementos enviados." if uncertain else "NO se envió."))
        lines+=["","Qué hacer: mire la ventana de Edge y pulse Iniciar proceso para continuar. No se repetirá a quien ya se le envió."]
        shown="\n".join(lines[:2]+(["Estudiante: "+person,""] if person else [])+lines[2:])
        logger.error("Diagnóstico | paso: %s | confirmados: %s",self.stage or "-",sent)
        if self.window is not None and self.window.winfo_exists(): self.window.destroy()
        win=self.window=tk.Toplevel(self.root);win.title("Diagnóstico");win.geometry("660x580");win.transient(self.root)
        bar=ttk.Frame(win,padding=10);bar.pack(side="bottom",fill="x")
        area=tk.Text(win,wrap="word",font=("Segoe UI",11),padx=16,pady=14,relief="flat");area.pack(fill="both",expand=True)
        area.insert("1.0",shown);area.tag_add("title","1.0","1.end");area.tag_configure("title",font=("Segoe UI",13,"bold"));area.configure(state="disabled")
        def copy():
            # El texto copiado no incluye al estudiante.
            try: tail="\n".join(diagnostics.logpath.read_text(encoding="utf-8").splitlines()[-30:])
            except OSError: tail="(registro no disponible)"
            self.root.clipboard_clear();self.root.clipboard_append("\n".join(lines)+"\n\nREGISTRO\n"+tail);button.configure(text="Copiado")
        button=ttk.Button(bar,text="Copiar diagnóstico",command=copy);button.pack(side="left")
        ttk.Button(bar,text="Cerrar",command=win.destroy).pack(side="right")
        win.lift();win.attributes("-topmost",True);win.after(1500,lambda:win.winfo_exists() and win.attributes("-topmost",False));win.bell()
    def _open_list(self):
        """Deja Outlook en Elementos enviados con la búsqueda hecha. Devuelve True si hay resultados."""
        limit=time.monotonic()+300
        while True:
            page=self.live_page()
            if page is None: self.phase.set("No se pudo abrir Outlook · no se envió nada");self.problem("No se pudo abrir Outlook. Revise la conexión, la sesión y que el panel de carpetas esté visible en Edge.",0);return False
            folder=page.get_by_text(re.compile(r"^\s*(Elementos enviados|Sent Items)\s*$",re.I)).filter(visible=True)
            if page.url.startswith("https://outlook.") and self.search_box(page) is not None and folder.count(): break
            if time.monotonic()>limit: self.phase.set("Outlook no está listo · no se envió nada");self.problem("Outlook no está listo. Revise la conexión, la sesión y que el panel de carpetas esté visible en Edge.",0);return False
            self.phase.set("Esperando Outlook · inicie sesión en Edge si se lo pide");yield 700
        self.phase.set("Buscando los mensajes enviados…")
        for attempt in range(3):
            try:
                folder.first.click(timeout=4000);yield 1500
                box=self.search_box(page)
                box.click(timeout=3000);box.fill(self.campaign.get(),timeout=3000);box.press("Enter",timeout=3000)
            except Exception as exc: report("Búsqueda para responder",exc);yield 2000;continue
            for _ in range(30):
                yield 700
                if any(plain(self.subject.get()) in plain(row["text"]) for row in self.page().evaluate(ROWS)): yield 1500;return True
        self.phase.set("La búsqueda no mostró los mensajes · no se envió nada");self.problem("La búsqueda no mostró los mensajes. Revise la conexión, la sesión y que el panel de carpetas esté visible en Edge.",0);return False
    def _send(self,people,review=False):
        camp=self.campaign.get();failures=sent=n=0;todo={mail:name for mail,name,_ in people};total=len(todo)
        if self.live_page() is None: self.connect()
        elif self.net.conversations:
            # Recarga para que cada conversación se vuelva a leer justo antes de responder.
            self.net.conversations.clear();self.live_page().reload(wait_until="commit",timeout=15000);yield 3000
        if not (yield from self._open_list()): return
        doubt=dict(self.db.execute("SELECT email,name FROM apologies WHERE campaign=? AND state='Envío incierto' AND updated<datetime('now','-2 minutes')",(camp,)).fetchall()) if not review else {}
        drafts=unclear=0
        result=dict(seen=0,unread=0,complete=0,blocked=0);subject=self.subject.get().strip();since=self.start.get()
        self.phase.set(f"Localizando mensajes · confirmados 0 de {total}")
        for value in self._conversations(subject,result,lambda row:any(plain(name) in row for name in [*todo.values(),*doubt.values()])):
            if not isinstance(value,tuple): yield value;continue
            text,items=value
            if not items: continue
            at=text.casefold().find(subject.casefold());own,found=assess(items,subject,since,text[at+len(subject):] if at>=0 else "")
            found=[f for f in found if f[0] in todo or f[0] in doubt]
            if len(found)!=1: continue
            if found[0][0] in doubt:
                # Aclara un envío incierto con lo que Outlook muestra ahora en la conversación.
                mail=found[0][0];name=doubt.pop(mail)
                if any(not i.get("IsDraft") and address(i.get("From") or i.get("Sender"))[0]==own and plain(i.get("Subject"))!=plain(subject) for i in items):
                    self.db.execute("UPDATE apologies SET state='Enviado confirmado por Outlook',updated=CURRENT_TIMESTAMP WHERE campaign=? AND email=?",(camp,mail));self.db.commit();self.refresh();continue
                # Sin respuesta visible solo se libera si quedó como borrador; si no, sigue incierto para no duplicar.
                if any(i.get("IsDraft") for i in items): self._release(camp,mail);todo[mail]=name;total+=1;self.refresh()
                else: unclear+=1;continue
            mail,_,state,_=found[0]
            if state=="Borrador pendiente": drafts+=1;continue
            if state!=APTO:
                # Cambió desde la lectura, por ejemplo porque el estudiante acaba de responder.
                self.db.execute("UPDATE recipients SET state=? WHERE campaign=? AND email=?",(state,camp,mail));self.db.commit();todo.pop(mail);self.refresh();continue
            name=todo[mail];n+=1
            display=next((address(x)[1] for i in items for x in i.get("ToRecipients") or [] if address(x)[0]==mail),"")
            self.phase.set(f"Enviando {n} de {total} · confirmados {sent}")
            self.db.execute("INSERT INTO apologies(campaign,email,name,state) VALUES(?,?,?,?)",(camp,mail,name,"Envío incierto"));self.db.commit()
            try: outcome=yield from self._deliver(mail,name,display,own,items,review)
            except GeneratorExit:
                if not self.clicked: self._release(camp,mail)
                raise
            if outcome=="ok":
                sent+=1;failures=0;todo.pop(mail)
                self.db.execute("UPDATE apologies SET state='Enviado confirmado por Outlook',updated=CURRENT_TIMESTAMP WHERE campaign=? AND email=?",(camp,mail));self.db.commit()
                if self.extra:
                    self.refresh();self.phase.set(f"Detenido · confirmados {sent} · la respuesta incluyó a otra persona")
                    self.problem("La respuesta salió, pero también incluyó otra dirección: "+", ".join(sorted(self.extra))+". Revise por qué antes de continuar.",sent,mail);return
            elif outcome=="uncertain":
                self.phase.set(f"Detenido: envío incierto · confirmados {sent} · no se pudo {self.stage}");self.status.set("Compruebe ese destinatario en Elementos enviados. Al volver a pulsar Iniciar proceso, la app lo aclarará con Outlook.");self.problem(AYUDA.get(self.stage,self.stage),sent,mail,True,True);return
            elif outcome=="rejected":
                self._release(camp,mail);self.phase.set("No se envió · descarte el borrador en Edge");self.status.set("La respuesta quedó abierta en Edge. Pulse Descartar allí para no dejar un borrador.");return
            else:
                self._release(camp,mail);failures+=1
                if failures>=3 or review or not sent: self.phase.set(f"Detenido · confirmados {sent} · no se pudo {self.stage}");self.status.set("No se envió esa respuesta. Envíe el diagnóstico.");self.problem(AYUDA.get(self.stage,self.stage),sent,mail,False,True);return
            self.refresh()
            if not todo and not doubt: break
            yield PAUSA
        self.phase.set(f"Envío terminado · {sent} de {total} confirmados")
        if unclear: self.status.set(f"{unclear} envío(s) siguen inciertos: compruébelos en Elementos enviados.")
        if todo: self.status.set(f"{len(todo)} quedaron pendientes"+(f"; {drafts} tienen un borrador: descártelo en Outlook" if drafts else "")+". Luego pulse Iniciar proceso para intentarlo de nuevo.")
    def _release(self,camp,mail):
        self.db.execute("DELETE FROM apologies WHERE campaign=? AND email=? AND state='Envío incierto'",(camp,mail));self.db.commit()
    def _control(self,tab,pattern):
        """Primer control visible cuyo nombre coincide, sea botón o elemento de menú."""
        pattern=re.compile(pattern,re.I)
        for role in ("button","menuitem"):
            found=tab.get_by_role(role,name=pattern).filter(visible=True)
            if found.count(): return found.first
    def _current(self,items):
        cid=next((i["ConversationId"] for i in items if i.get("ConversationId")),None)
        cid=cid.get("Id") if isinstance(cid,dict) else cid
        return self.net.conversations.get(same_id(cid),items) if cid else items
    def _replies(self,own,mail,items):
        return sum(1 for i in items if not i.get("IsDraft") and address(i.get("From") or i.get("Sender"))[0]==own and mail in {address(x)[0] for x in i.get("ToRecipients") or []})
    def _dismiss(self,tab):
        """Cierra el aviso sin aceptar un envío incompleto."""
        zone=tab.locator('[role=dialog],[role=alertdialog]').filter(visible=True)
        for pattern in (r"^\s*(Cancelar|Cancel|No enviar|Don.t send|Volver|Go back|Seguir editando|Keep editing|Esperar|Wait|No)\s*$",r"^\s*(Aceptar|OK|Entendido|Got it|Cerrar|Close)\s*$"):
            choice=zone.get_by_role("button",name=re.compile(pattern,re.I)).filter(visible=True)
            if choice.count():
                # "Aceptar" es ambiguo si también se ofrece enviar.
                if "Aceptar" in pattern and zone.get_by_role("button",name=re.compile(r"enviar|send|^\s*s[ií]\s*$|yes",re.I)).count(): return False
                choice.first.click(timeout=3000);return True
        return False
    def _explain(self,tab):
        """Registra dónde falló y los nombres de los controles, sin datos personales."""
        logger.error("Envío | paso: %s",self.stage)
        if tab is None: return
        try:
            logger.info("Envío | página: %s",re.sub(r"[^/]{25,}","[id]",urlsplit(tab.url).netloc+urlsplit(tab.url).path))
            for label in tab.evaluate("() => [...document.querySelectorAll('[contenteditable=true],[role=textbox],button,[role=button],[role=menuitem]')].filter(e=>e.offsetParent!==null).slice(0,150).map(e=>e.tagName+' '+(e.getAttribute('role')||'')+' ; '+(e.getAttribute('aria-label')||e.title||(e.isContentEditable?'(editable)':e.innerText)||''))"):
                if re.search(r"env|send|respon|reply|cuerpo|body|; para\b|; to\b|descart|discard|editable",label,re.I): logger.info("Control | %s",EMAIL.sub("[correo]",label[:60]))
        except Exception as exc: report("Inspección de controles",exc)
    def _deliver(self,mail,name,display,own,items,review):
        """Responde al mensaje abierto. ok | rejected (el usuario no aprobó) | failed (no se pulsó Enviar) | uncertain (se pulsó y no hubo confirmación)."""
        self.extra=set();self.clicked=False;opened=False;self.stage="mostrar el mensaje";self.notice=None;tab=None
        try:
            tab=self.page()
            if tab.locator(EDITOR).filter(visible=True).count(): raise RuntimeError("Another draft is open")
            for _ in range(24):
                yield 400
                # El panel de lectura (fuera de la lista) debe mostrar ya a este estudiante.
                if plain(name) in plain(tab.evaluate(PANE)): break
            else: raise RuntimeError("Message not shown")
            self.stage="encontrar el botón Responder";reply=None
            for _ in range(20):
                reply=self._control(tab,r"^\s*(Responder|Reply)\s*$")
                if reply is not None: break
                yield 400
            if reply is None: raise RuntimeError("Reply unavailable")
            yield 700
            self.stage="abrir la respuesta"
            # Un solo clic: repetirlo podría crear varios borradores.
            reply.click(timeout=4000);opened=True
            for _ in range(50):
                yield 500
                editor=tab.locator(EDITOR).filter(visible=True)
                button=self._control(tab,SEND)
                if editor.count() and button is not None: break
            else: raise RuntimeError("Compose unavailable")
            yield 800
            self.stage="escribir el texto"
            editor=editor.first;editor.click(timeout=3000,position={"x":15,"y":10});tab.keyboard.press("Control+Home")
            text=[p.format(name=name) for p in CUERPO]
            # Si Outlook ya puso su firma, no se escribe otra.
            signed=editor.evaluate("e=>{const s=e.querySelector('#Signature');return !!s&&(s.innerText.trim().length>0||!!s.querySelector('img'))}")
            if signed: text[-1]=text[-1].split("\n")[0]
            if signed not in self.net.shapes: self.net.shapes.add(signed);logger.info("Envío | firma de Outlook presente: %s",signed)
            for p in text:
                for line in p.split("\n"): tab.keyboard.insert_text(line);tab.keyboard.press("Enter")
                tab.keyboard.press("Enter")
            yield 800
            self.stage="comprobar el texto"
            squash=lambda t:re.sub(r"[\s\u200b-\u200d\ufeff]+","",t)
            if squash(editor.inner_text(timeout=2000)).count(squash("".join(text)))!=1: raise RuntimeError("Body mismatch")
            self.stage="comprobar el destinatario"
            seen=tab.evaluate(RECIPIENT,EDITOR);to=plain(seen["to"] or seen["area"])
            if seen["to"] and ({a.rstrip(".") for a in EMAIL.findall(to)}-{mail} or (own and own in to)): raise RuntimeError("Recipient mismatch")
            if not (mail in to or (display and plain(display) in to)): raise RuntimeError("Recipient not shown")
            if review:
                tab.bring_to_front();self.phase.set("Revise la respuesta en Edge")
                if not messagebox.askyesno("Revisar en Edge",f"Mire la ventana de Edge:\n\n• Para: {mail}\n• Texto, nombre y una sola firma\n\n¿Está correcto? Si pulsa Sí, se envía de verdad.",icon="warning",parent=self.root): return "rejected"
            before=tab.evaluate(NOTICE)
            self.net.process();mark=len(self.net.sent);mine=self._replies(own,mail,self._current(items))
            for attempt in range(5):
                # Espera a que la imagen de la firma termine de cargar y deje de cambiar.
                self.stage="cargar la imagen de la firma";self.notice=None;calm=0;last=None
                for _ in range(80):
                    yield 500
                    now=tab.evaluate(IMAGES,EDITOR)
                    calm=calm+1 if now["ready"] and now["key"]==last else 0
                    last=now["key"]
                    if calm>=8+attempt*8: break
                button=self._control(tab,SEND)
                if button is None: raise RuntimeError("Send unavailable")
                self.stage="confirmar el envío";self.clicked=True;notice=None
                button.click(timeout=4000)
                for _ in range(90):
                    yield 500
                    self.page()
                    for proof in self.net.sent[mark:]:
                        if proof["ok"] and (not proof["to"] or mail in proof["to"]):
                            self.extra=proof["to"]-{mail,own}
                            return "ok"
                        logger.error("Envío | respuesta no válida | correcto: %s | destinatarios: %d | incluye al estudiante: %s",proof["ok"],len(proof["to"]),mail in proof["to"]);return "uncertain"
                    # Segunda evidencia: la conversación ya contiene una respuesta nuestra que no es borrador.
                    if self._replies(own,mail,self._current(items))>mine: return "ok"
                    notice=next((t for t in tab.evaluate(NOTICE) if t not in before),None)
                    if notice: break
                if not notice: break
                # Outlook mostró un aviso: solo se reintenta si la redacción sigue abierta, es decir, sin enviar.
                logger.info("Envío | aviso de Outlook: %s",EMAIL.sub("[correo]"," ".join(notice.split()))[:250])
                self.stage="cerrar el aviso de Outlook";self.notice=EMAIL.sub("[correo]"," ".join(notice.split()))[:250]
                if not self._dismiss(tab): return "uncertain"
                yield 1500
                self.net.process()
                if len(self.net.sent)>mark or not tab.locator(EDITOR).filter(visible=True).count(): return "uncertain"
                self.clicked=False
                self.notice=EMAIL.sub("[correo]"," ".join(notice.split()))[:250]
            else: raise RuntimeError("Outlook keeps warning")
            logger.error("Envío | sin confirmación de Outlook | últimas acciones: %s",", ".join(self.net.actions));self._explain(tab);return "uncertain"
        except Exception as exc:
            report("Envío",exc);self._explain(tab)
            if self.clicked: return "uncertain"
            if opened:
                try:
                    discard=self._control(tab,r"^\s*(Descartar|Discard)\b")
                    if discard is not None:
                        discard.click(timeout=2000);tab.wait_for_timeout(500)
                        sure=tab.locator('[role=dialog] button,[role=alertdialog] button').filter(visible=True,has_text=re.compile(r"^\s*(Aceptar|OK|Descartar|Discard|Sí|Yes)\s*$",re.I))
                        if sure.count(): sure.first.click(timeout=2000);tab.wait_for_timeout(500)
                except Exception as exc2: report("Descartar borrador",exc2)
            return "failed"
