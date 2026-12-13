# Del Río VBA Sync | 0.5.2 | 13-12-2026 | OpenAI ChatGPT
import vault, inventory, history, tracing
import backup
import audit
import os, re, hashlib, shutil, tempfile, difflib, json
from pathlib import Path
from datetime import datetime
from contextlib import contextmanager
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

def require(ok,msg):
    if not ok:
        raise ValueError(msg)

def digest(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()

def stamp():
    return datetime.now().strftime('%Y%m%d_%H%M%S_%f')

def copyNew(a,b):
    with a.open('rb') as src,b.open('xb') as dst:
        shutil.copyfileobj(src,dst)

def closed(p):
    require(not (p.parent/('~$'+p.name)).exists(),'Cierra el libro en Excel antes de continuar.')

def target(p,s):
    require(re.fullmatch(r'[\w .()-]{1,60}',s) and s.strip(' .'),'Usa letras, números, espacios, guion o paréntesis en el sufijo.')
    return p.with_name(p.stem+s+p.suffix)

@contextmanager
def excel(p,write=False):
    import win32com.client
    app=win32com.client.DispatchEx('Excel.Application')
    book=None
    try:
        app.EnableEvents=False
        app.AutomationSecurity=3
        book=app.Workbooks.Open(str(p),UpdateLinks=0,ReadOnly=not write,AddToMru=False)
        require(not write or not book.ReadOnly,'Copia abierta en solo lectura.')
        require(book.HasVBProject and not book.VBProject.Protection,'Proyecto ausente o bloqueado.')
        yield book
    finally:
        try:
            if book is not None:
                book.Close(False)
        finally:
            app.Quit()

def components(book):
    return {v.Name:v for v in book.VBProject.VBComponents}

def readCode(v):
    m=v.CodeModule
    return m.Lines(1,m.CountOfLines).replace('\r\n','\n').rstrip('\n') if m.CountOfLines else ''

def snapshot(book):
    return {k:readCode(v) for k,v in components(book).items()}

def index(data,folder):
    folder.mkdir()
    items={}
    pat=r'(?im)^[ \t]*(?:(?:private|public|friend|static)\s+)*(sub|function|property[ \t]+(?:get|let|set))[ \t]+(\w+)'
    for mod,body in data.items():
        for match in re.finditer(pat,body):
            kind,name=match.groups()
            end=re.search(r'(?im)^[ \t]*end[ \t]+'+kind.split()[0]+r'\b.*',body[match.end():])
            key=f'{mod}.{name}.{kind.split()[-1]}'
            items[key]=(name,body[match.start():match.end()+end.end() if end else len(body)],body.count('\n',0,match.start())+1)
    links=lambda keys:', '.join('[['+k+']]' for k in sorted(keys)) or '—'
    edges={}
    for key,(_,code,_) in items.items():
        words=set(re.findall(r'\w+',re.sub(r'"[^"]*"|\x27[^\n]*','',code).lower()))
        edges[key]={k for k,(n,_,_) in items.items() if n.lower() in words and k!=key}
    for k,(_,code,line) in items.items():
        note=f'# {k}\n\nLínea {line} · Posibles llamadas {links(edges[k])}\n\nPosibles invocadores {links(x for x in edges if k in edges[x])}\n\n```vb\n{code}\n```\n'
        (folder/(k+'.md')).write_text(note,encoding='utf8')
    (folder/'Indice.md').write_text('# Rutinas · relaciones estimadas por nombre\n\n'+links(items).replace(']], [[',']]\n\n[['),encoding='utf8')

def publish(p,c,h,hc):
    closed(p)
    closed(c)
    require(digest(p)==h and digest(c)==hc,'El original o la copia cambió. Repite la exportación o genera otra prueba.')
    backup=target(p,'_Respaldo_'+stamp())
    copyNew(p,backup)
    with tempfile.TemporaryDirectory(dir=p.parent) as d:
        tmp=Path(d)/p.name
        copyNew(c,tmp)
        require(digest(backup)==digest(p)==h and digest(tmp)==hc,'Conflicto de versiones.')
        os.replace(tmp,p)
    return backup

class Manager:
    def __init__(self,root):
        root.title('Del Río VBA Sync  ·  0.5.2')
        root.geometry('980x650')
        root.configure(bg='#102840')
        ico=Path(__file__).with_name('sync.ico')
        if ico.exists():
            root.iconbitmap(str(ico))
        tk.Label(root,text='Del Río   /   VBA Sync',font=('Segoe UI',21,'bold'),fg='#66ead2',bg='#102840').pack(anchor='w',padx=24,pady=16)
        self.root = root
        self.s = tk.StringVar(value='_Prueba_01')
        tabs = ttk.Notebook(root)
        tabs.pack(fill='x', padx=20)
        groups = (
            ('1. Exportar y revisar', (
                ('Exportar', self.export, 'Extrae el código y el inventario de un libro XLSM cerrado.'),
                ('Carpeta', self.folder, 'Abre los archivos de la última exportación.'),
                ('Inventario', self.inventoryView, 'Consulta fórmulas, controles y gráficos.'),
                ('Mapa y auditoría', self.mapView, 'Explora llamadas, eventos y dependencias posibles.'),
                ('Iniciar diagnóstico', self.traceStart, 'Crea una copia para registrar la ejecución en Excel.'),
                ('Finalizar diagnóstico', self.traceEnd, 'Genera el informe Markdown y el mapa de ejecución.'),
                ('Guía rápida', self.guide, 'Abre las instrucciones de uso.'),
            )),
            ('2. Aplicar cambios', (
                ('Comparar', self.diff, 'Muestra qué código cambió desde la exportación.'),
                ('Crear prueba', self.build, 'Aplica el código editado a una copia con el sufijo indicado.'),
                ('Publicar', self.release, 'Sustituye el libro seleccionado tras confirmar y guardar un respaldo.'),
            )),
            ('3. Respaldar en Obsidian y GitHub', (
                ('Configurar bóveda', self.configureVault, 'Elige la bóveda y los nombres de sus carpetas.'),
                ('Notas a Obsidian', self.vault, 'Actualiza las fichas y el inventario del libro exportado.'),
                ('GitHub privado', self.github, 'Envía el código a una rama nueva de un repositorio privado.'),
                ('Respaldar ambos', self.backupBoth, 'Actualiza Obsidian y el repositorio privado del proyecto.'),
                ('Importar historial', self.historical, 'Carga varias revisiones de una herramienta y crea sus etiquetas.'),
            )),
        )
        for title, actions in groups:
            tab = ttk.Frame(tabs, padding=8)
            tabs.add(tab, text=title)
            for row, (label, action, description) in enumerate(actions):
                ttk.Button(tab, text=label, width=24,
                           command=lambda f=action: self.run(f)).grid(row=row, column=0, sticky='w', pady=2)
                ttk.Label(tab, text=description, wraplength=600).grid(row=row, column=1, sticky='w', padx=12)
            if actions[0][1] == self.diff:
                ttk.Label(tab, text='Sufijo de la copia').grid(row=len(actions), column=0, sticky='w')
                ttk.Entry(tab, textvariable=self.s, width=20).grid(row=len(actions), column=1, sticky='w', padx=12)
        self.status = tk.StringVar(value='Listo')
        status = ttk.Frame(root, padding=8)
        status.pack(fill='x', padx=20)
        ttk.Label(status, textvariable=self.status, wraplength=850).pack(anchor='w')
        self.bar = ttk.Progressbar(status, maximum=100)
        self.bar.pack(fill='x', pady=(4, 0))
        from tkinter.scrolledtext import ScrolledText
        self.out=ScrolledText(root,font=('Consolas',10),wrap='word',padx=14,pady=14)
        self.out.pack(fill='both',expand=True,padx=20,pady=18)
        self.p=None
        self.log('Selecciona un .xlsm local de confianza y cerrado. Mantén abierta esta ventana durante el ciclo de trabajo.\nEdita únicamente Codigo. Prueba la copia y ciérrala sin guardar antes de publicar.')
    def log(self,msg):
        self.out.insert('end',str(msg)+'\n\n')
        self.out.see('end')
    def guide(self):
        os.startfile(str(Path(__file__).with_name('Guia.md')))

    def progress(self, message, done=None, total=None):
        if not total:
            self.bar.configure(value=0)
        else:
            percent = min(100, int(100 * done / total))
            self.bar.configure(value=percent)
            message = f'{message} · {percent}% · Falta {100-percent}%'
        self.status.set(message)
        self.root.update_idletasks()

    def run(self, f):
        self.bar.configure(value=0)
        self.progress('Preparando operación…')
        try:
            require(self.p or f in (self.export, self.configureVault, self.historical, self.guide),
                    'Primero exporta un libro.')
            require(not getattr(self,'traceFile',None) or f not in (self.export,self.traceStart,self.release),
                    'Finaliza el diagnóstico actual antes de cambiar de libro.')
            f()
            if self.status.get() == 'Preparando operación…':
                self.progress('Listo')
        except Exception as exc:
            self.progress('Operación detenida')
            self.log(str(exc))
            messagebox.showerror('Operación detenida', str(exc))

    def inventoryView(self):
        os.startfile(str(self.src.parent/'Inventario'))

    def traceStart(self):
        from tkinter.simpledialog import askstring
        query=askstring('Diagnóstico','Vacío para general o módulos y rutinas separados por comas')
        if query is None:return
        require(digest(self.p)==self.h,'Exporta otra vez el libro.')
        edits,omitted=tracing.instructions(self.base,query)
        require(edits and 'delriotrace' not in str(self.base).lower(),'Sin coincidencias o nombre DelRioTrace ocupado.')
        p=target(self.p,'_Diagnostico_'+stamp())
        copyNew(self.p,p)
        with excel(p,True) as book:
            parts=components(book)
            mod=book.VBProject.VBComponents.Add(1)
            mod.Name='modDelRioTrace'
            mod.CodeModule.AddFromString(tracing.LOGGER.replace('\n','\r\n'))
            for name,rows in edits.items():
                for line,code in sorted(rows,reverse=True):
                    parts[name].CodeModule.InsertLines(line,code)
            book.Save()
        self.traceFile=Path(str(p)+'.trace.tsv')
        self.traceRoot=self.src.parent
        self.traceCount=0
        self.omitted=omitted
        self.log(f'Copia de diagnóstico: {p}. Abre, compila y prueba solo la copia. Omitidas: {omitted}')
        os.startfile(str(p.parent))
        self.watchTrace()

    def watchTrace(self):
        if not getattr(self,'traceFile',None):return
        try:
            rows,_,_=tracing.read(self.traceFile)
            if len(rows)>self.traceCount:
                self.log('\n'.join(rows[self.traceCount:][-30:]))
                self.traceCount=len(rows)
        except OSError:
            pass
        self.timer=self.root.after(1300,self.watchTrace)

    def traceEnd(self):
        require(getattr(self,'traceFile',None),'Inicia diagnóstico primero.')
        rows,edges,stack=tracing.read(self.traceFile)
        require(rows,'No hay eventos registrados. Ejecuta una macro de la copia local.')
        self.root.after_cancel(self.timer)
        out=self.traceRoot/('Diagnostico_'+stamp())
        out.mkdir()
        (out/'Diagnostico.md').write_text('# Ejecución VBA\n\nOmitidas: '+str(self.omitted)+'\n\nSin salida registrada: '+str(stack)+'\n\nFecha · Timer · acción · rutina · eventos · cálculo · Err.Number\n\n```text\n'+'\n'.join(rows)+'\n```',encoding='utf8')
        inventory.flow(self.base,self.info,out,edges)
        self.traceFile=None
        self.log(out)
        os.startfile(str(out))

    def historical(self):
        from tkinter.simpledialog import askstring
        files=filedialog.askopenfilenames(title='Revisiones de UNA herramienta',filetypes=[('Excel VBA','*.xlsm')])
        if not files:return
        paths=sorted([Path(x).resolve() for x in files if not Path(x).name.startswith('~$')],key=lambda p:(not history.suffix(p),history.order(history.suffix(p)),p.stat().st_mtime))
        name=askstring('Importación histórica','Nombre estable del proyecto, por ejemplo Muros')
        if not name:return
        cfg=json.loads(vault.PREFS.read_text(encoding='utf8')) if vault.PREFS.exists() else self.configureVault()
        if not cfg:return
        root=vault.validate(cfg)/cfg['folders'][0]
        destination = vault.chooseDestination(self.root, cfg, name)
        if destination is None:
            return
        w=tk.Toplevel(self.root)
        w.title('Revisiones · '+name)
        w.grab_set()
        ttk.Label(w,text='Edita revisión y orden. El número identifica el archivo. Quita filas para excluir. La última fila será la vigente.').pack()
        box=tk.Text(w,width=110,height=17)
        box.pack()
        numbers=[]
        for i,p in enumerate(paths,1):
            rev=history.suffix(p)
            if rev.isdigit():numbers.append(int(rev))
            box.insert('end',f'{rev or "?"} | {i} | {p.name} | {datetime.fromtimestamp(p.stat().st_mtime):%Y-%m-%d} | {p.stat().st_size} bytes\n')
        gaps=[(x,y) for x,y in zip(numbers,numbers[1:]) if y>x+1]
        ttk.Label(w,text='Posibles saltos entre revisiones: '+str(gaps)+' · Corrige los signos ?').pack()
        accepted=[]
        def accept():
            try:
                accepted.extend(history.parse(box.get('1.0','end'),paths))
                w.destroy()
            except Exception as e:
                messagebox.showerror('Revisar listado',str(e),parent=w)
        ttk.Button(w,text='Preparar importación',command=accept).pack()
        self.root.wait_window(w)
        if not accepted:return
        batch=[]
        records={}
        previous={}
        folder=paths[0].parent/('Historico_'+stamp())
        folder.mkdir()
        self.log(folder)
        total = len(accepted)
        for completed, (rev, p) in enumerate(accepted):
            self.progress(f'Abriendo {p.name} · {completed+1}/{total} · Preparación local', completed, total)
            closed(p)
            self.log('Leyendo '+p.name)
            self.root.update_idletasks()
            out=folder/rev
            with excel(p) as book:
                data=snapshot(book)
                types={k:v.Type for k,v in components(book).items()}
                info=inventory.capture(book, data, out,
                    lambda step: self.progress(f'{completed+1}/{total} · {p.name} · {step}', completed, total))
            require(any(x.strip() for x in data.values()),'Sin VBA: '+p.name)
            signatures=history.signatures(data,info)
            records[rev]=history.changes(previous,signatures)
            previous=signatures
            batch.append((rev,history.files(data,out)))
        self.progress('Libros leídos. Generando mapa y preparando Obsidian…')
        inventory.flow(data,info,out)
        structured=vault.prepare(cfg,name,data,types,destination)
        summary,save=structured
        dest=destination/cfg['folders'][9]/'Importaciones'
        def persist(repo):
            self.progress('GitHub procesado. Actualizando Obsidian…')
            recordsMd={name+'--Rev-'+r+'.md':(f'# {name} · {r}\n\n[GitHub](https://github.com/{repo}/tree/vba-rev-{r})\n\n'+v).encode() for r,v in records.items()}
            changes,_=backup.plan(dest,recordsMd,repo)
            backup.apply(dest,changes)
            save()
            self.saveInventory(name,out,destination)
            vault.rememberDestination(cfg,name,destination)
        def confirm(msg):
            approved = messagebox.askyesno('Importar historial',f'{len(batch)} versiones. Vigente en Obsidian: {rev}. Revisa los inventarios locales en {folder}.\n'+msg,default='no')
            self.progress('Guardando historial en GitHub…' if approved else 'Envío cancelado. Inventarios conservados.')
            return approved
        self.progress('Comprobando cuenta y repositorio GitHub…')
        backup.sync(data,root,name,confirm,self.log,(summary,persist),batch=batch)

        if not self.status.get().startswith('Envío cancelado'):
            self.progress('Historial guardado en GitHub y Obsidian', 1, 1)

    def saveInventory(self,name,out,destination):
        folder=destination/'Inventario'
        files=history.files({},out)
        changes,_=backup.plan(folder,files,'inventory/'+name)
        backup.apply(folder,changes)

    def export(self):
        name=filedialog.askopenfilename(filetypes=[('Excel VBA','*.xlsm')])
        if not name:
            return
        p=Path(name).resolve()
        closed(p)
        require(p.suffix.lower()=='.xlsm','Solo XLSM.')
        self.progress(f'Verificando archivo · {p.name}')
        h=digest(p)
        d=p.parent/(p.stem+'_VBA_'+stamp())
        src=d/'Codigo'
        src.mkdir(parents=True)
        raw=d/'Originales'
        raw.mkdir()
        types={}
        self.progress(f'Abriendo Excel · {p.name}')
        with excel(p) as book:
            parts = components(book)
            base = {}
            for completed, (k, v) in enumerate(parts.items()):
                self.progress(f'Exportando VBA · {k} · {completed+1}/{len(parts)}', completed, len(parts))
                base[k] = readCode(v)
                types[k]=v.Type
                ext={1:'.bas',2:'.cls',3:'.frm',100:'.cls'}[v.Type]
                v.Export(str(raw/(k+ext)))
                (src/(k+'.vba')).write_text(base[k],encoding='utf8')
            self.progress('VBA exportado. Iniciando inventario…')
            info=inventory.capture(book,base,d/'Inventario', self.progress)
        self.progress('Generando mapa e índice de rutinas…')
        inventory.flow(base,info,d/'Inventario')
        self.info=info
        self.log(f"Inventario: {len(info['graficos'])} gráficos, {len(info['formulas'])} fórmulas, {len(info['avisos'])} avisos.")
        (d/'Proyecto.json').write_text(json.dumps(dict(libro=p.name,sha256=h,tipos=types),indent=2),encoding='utf8')
        index(base,d/'Notas')
        self.types=types
        self.p,self.h,self.src,self.base,self.c=p,h,src,base,None
        self.log(f'{p}\n{len(base)} componentes exportados en {d}')
        self.progress('Exportación completa', 1, 1)
        self.folder()
    def folder(self):
        os.startfile(self.src.parent)
    def diff(self):
        require({x.name for x in self.src.iterdir()}=={k+'.vba' for k in self.base},'No agregues, renombres ni retires archivos en Codigo.')
        data={k:(self.src/(k+'.vba')).read_text(encoding='utf-8-sig').rstrip('\n') for k in self.base}
        changes={k for k in data if data[k]!=self.base[k]}
        for k in sorted(changes):
            self.log('\n'.join(difflib.unified_diff(self.base[k].splitlines(),data[k].splitlines(),k,k,lineterm='')))
        self.log(f'{len(changes)} componentes modificados.')
        return data,changes
    def configureVault(self):
        cfg=vault.configure(self.root)
        if cfg:
            self.log('Configuración guardada: '+cfg['root'])
        return cfg

    def backupBoth(self,localOnly=False):
        from tkinter.simpledialog import askstring
        prefs=Path.home()/'.delrio-sync.json'
        settings=json.loads(prefs.read_text(encoding='utf8')) if prefs.exists() else {}
        key=str(self.p)
        name=askstring('Proyecto estable','Usa el mismo nombre para todas las revisiones (ej. Muros)',initialvalue=settings.get(key,backup.slug(self.p.stem)))
        if not name:
            return
        cfg=json.loads(vault.PREFS.read_text(encoding='utf8')) if vault.PREFS.exists() else self.configureVault()
        if not cfg:
            return
        path=vault.validate(cfg)/cfg['folders'][0]
        require(digest(self.p)==self.h,'El libro cambió. Exporta de nuevo.')
        def approve(message):
            if not messagebox.askyesno('Respaldar el código del libro exportado',message,default='no'):
                self.progress('Respaldo cancelado')
                return False
            self.progress('Guardando respaldo…')
            settings.update({key:name,'folder':str(path)})
            prefs.write_text(json.dumps(settings),encoding='utf8')
            return True
        destination = vault.chooseDestination(self.root, cfg, name)
        if destination is None:
            return
        require(self.diff()[0]==self.base,'Hay código externo sin publicar. Exporta el libro aprobado antes de respaldar.')
        structured=vault.prepare(cfg,name,self.base,self.types,destination)
        summary,baseWrite=structured
        out=self.src.parent/'Inventario'
        def writeAll():
            self.progress('Actualizando las notas y el inventario en Obsidian…')
            baseWrite()
            self.saveInventory(name,out,destination)
            vault.rememberDestination(cfg,name,destination)
            self.progress('Respaldo completado', 1, 1)
        structured=(summary+' · incluye inventario, fórmulas, controles y gráficos',writeAll)
        if localOnly:
            summary,write=structured
            if approve('Actualizar solo Obsidian?\n'+summary):
                write()
                self.log(summary)
        else:
            backup.sync(self.base,path,name,approve,self.log,structured,extra=history.files({},out))

    def mapView(self):
        import webbrowser
        self.progress('Analizando llamadas y dependencias…')
        data,_=self.diff()
        out=self.src.parent/('Mapa_'+stamp())
        total,count=audit.report(data,out)
        self.log(f'{total} rutinas · {count} avisos. {out}')
        inventory.flow(data,self.info,out)
        self.progress('Mapa generado', 1, 1)
        webbrowser.open((out/'Flujo.html').as_uri())
        self.log('Mapa de rutinas y contexto para IA: '+str(out/'Mapa.html'))

    def vault(self):
        self.backupBoth(True)

    def github(self):
        from tkinter.simpledialog import askstring
        repo=askstring('GitHub privado','Tu usuario/repositorio privado. Usa gh auth login en tu equipo o gh auth switch para cambiar de cuenta.')
        if repo:
            url=audit.push(self.diff()[0],repo.strip(),lambda msg:messagebox.askyesno('Confirmar envío',msg,default='no'))
            if url:
                self.log(url)

    def build(self):
        data,changes=self.diff()
        require(changes,'No hay cambios.')
        p=self.p
        closed(p)
        c=target(p,self.s.get())
        require(not c.exists() and digest(p)==self.h,'El sufijo ya existe o cambió el libro original.')
        if not messagebox.askyesno('Aplicar en copia',f'¿Aplicar los cambios mostrados en {c.name}?'):
            return
        with tempfile.TemporaryDirectory(dir=p.parent) as d:
            tmp=Path(d)/c.name
            copyNew(p,tmp)
            require(digest(tmp)==self.h,'Cambió el libro.')
            with excel(tmp,True) as book:
                require(snapshot(book)==self.base,'El código de origen cambió.')
                parts=components(book)
                for completed, k in enumerate(sorted(changes)):
                    self.progress(f'Aplicando VBA · {k}', completed, len(changes))
                    m=parts[k].CodeModule
                    require(data[k].strip() and not re.search(r'(?im)^\s*attribute\s+',data[k]),'Código vacío o atributos en '+k)
                    if m.CountOfLines:
                        m.DeleteLines(1,m.CountOfLines)
                    m.AddFromString(data[k].replace('\n','\r\n'))
                self.progress('Guardando y verificando la copia en Excel…')
                book.Save()
            with excel(tmp) as book:
                require(snapshot(book)==data,'Excel alteró el texto VBA. No se publica la prueba.')
            copyNew(tmp,c)
        self.c,self.hc,self.test=c,digest(c),data
        self.progress('Copia de prueba verificada', 1, 1)
        self.log(f'Prueba creada en {c}\nCompila el proyecto y ensaya en Excel. Cierra sin guardar.')
        index(data,self.src.parent/('NotasPrueba_'+stamp()))
        os.startfile(str(p.parent))
    def release(self):
        require(self.c,'Genera una prueba primero.')
        require(self.diff()[0]==self.test,'Hay cambios posteriores en Codigo.')
        if messagebox.askyesno('Confirmar reemplazo',f'¿Compilaste y probaste {self.c.name} y autorizas reemplazar {self.p} con respaldo? Se sustituirá el libro completo.',default='no'):
            b=publish(self.p,self.c,self.h,self.hc)
            self.p=None
            self.log(f'Publicado. Respaldo en {b}. Exporta de nuevo para continuar.')

if __name__=='__main__':
    root=tk.Tk()
    Manager(root)
    root.mainloop()
