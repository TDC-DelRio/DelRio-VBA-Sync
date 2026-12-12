# Del Río VBA Sync | 0.3 | 12-12-2026 | OpenAI ChatGPT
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
        root.title('Del Río VBA Sync  ·  0.3')
        root.geometry('850x610')
        root.configure(bg='#102840')
        ico=Path(__file__).with_name('sync.ico')
        if ico.exists():
            root.iconbitmap(str(ico))
        tk.Label(root,text='Del Río   /   VBA Sync',font=('Segoe UI',21,'bold'),fg='#66ead2',bg='#102840').pack(anchor='w',padx=24,pady=16)
        row=ttk.Frame(root,padding=10)
        row.pack(fill='x',padx=20)
        self.s=tk.StringVar(value='_Prueba_01')
        ttk.Label(row,text='Sufijo').pack(side='left')
        ttk.Entry(row,textvariable=self.s,width=18).pack(side='left',padx=6)
        for label,fn in [('1  Exportar',self.export),('Carpeta',self.folder),('2  Comparar',self.diff),('3  Crear prueba',self.build),('4  Publicar',self.release)]:
            ttk.Button(row,text=label,command=lambda f=fn:self.run(f)).pack(side='left',padx=3)
        extra=ttk.Frame(root,padding=8)
        extra.pack(fill='x',padx=20)
        for label,fn in [('Respaldar ambos',self.backupBoth),('Mapa y auditoría',self.mapView),('Notas a Obsidian',self.vault),('GitHub privado',self.github)]:
            ttk.Button(extra,text=label,command=lambda f=fn:self.run(f)).pack(side='left',padx=4)
        ttk.Button(extra,text='Guía rápida',command=lambda:os.startfile(str(Path(__file__).with_name('Guia.md')))).pack(side='right')
        from tkinter.scrolledtext import ScrolledText
        self.out=ScrolledText(root,font=('Consolas',10),wrap='word',padx=14,pady=14)
        self.out.pack(fill='both',expand=True,padx=20,pady=18)
        self.p=None
        self.log('Selecciona un .xlsm local de confianza y cerrado. Mantén abierta esta ventana durante el ciclo de trabajo.\nEdita únicamente Codigo. Prueba la copia y ciérrala sin guardar antes de publicar.')
    def log(self,msg):
        self.out.insert('end',str(msg)+'\n\n')
        self.out.see('end')
    def run(self,f):
        try:
            require(self.p or f==self.export,'Primero exporta un libro.')
            f()
        except Exception as e:
            messagebox.showerror('Operación detenida',str(e))
    def export(self):
        name=filedialog.askopenfilename(filetypes=[('Excel VBA','*.xlsm')])
        if not name:
            return
        p=Path(name).resolve()
        closed(p)
        require(p.suffix.lower()=='.xlsm','Solo XLSM.')
        h=digest(p)
        d=p.parent/(p.stem+'_VBA_'+stamp())
        src=d/'Codigo'
        src.mkdir(parents=True)
        raw=d/'Originales'
        raw.mkdir()
        types={}
        with excel(p) as book:
            base=snapshot(book)
            for k,v in components(book).items():
                types[k]=v.Type
                ext={1:'.bas',2:'.cls',3:'.frm',100:'.cls'}[v.Type]
                v.Export(str(raw/(k+ext)))
                (src/(k+'.vba')).write_text(base[k],encoding='utf8')
        (d/'Proyecto.json').write_text(json.dumps(dict(libro=p.name,sha256=h,tipos=types),indent=2),encoding='utf8')
        index(base,d/'Notas')
        self.p,self.h,self.src,self.base,self.c=p,h,src,base,None
        self.log(f'{p}\n{len(base)} componentes exportados en {d}')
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
    def backupBoth(self):
        from tkinter.simpledialog import askstring
        prefs=Path.home()/'.delrio-sync.json'
        settings=json.loads(prefs.read_text(encoding='utf8')) if prefs.exists() else {}
        key=str(self.p)
        name=askstring('Proyecto estable','Usa el mismo nombre para todas las revisiones (ej. Muros)',initialvalue=settings.get(key,backup.slug(self.p.stem)))
        if not name:
            return
        root=settings.get('folder')
        if not root or not Path(root).is_dir() or not messagebox.askyesno('Destino de Obsidian','¿Usar esta carpeta base? Pulsa No para elegir otra.\n'+root):
            root=filedialog.askdirectory(title='Carpeta base dentro de tu bóveda, por ejemplo 05_Proyectos')
            if not root:
                return
        path=Path(root).resolve()
        require(any((f/'.obsidian').is_dir() for f in [path,*path.parents]) and '.obsidian' not in path.parts,'Selecciona una carpeta dentro de la bóveda.')
        require(digest(self.p)==self.h,'El libro cambió. Exporta de nuevo.')
        def approve(message):
            if not messagebox.askyesno('Respaldar el código del libro exportado',message,default='no'):
                return False
            settings.update({key:name,'folder':str(path)})
            prefs.write_text(json.dumps(settings),encoding='utf8')
            return True
        require(self.diff()[0]==self.base,'Hay código externo sin publicar. Exporta el libro aprobado antes de respaldar.')
        backup.sync(self.base,path,name,approve,self.log)

    def mapView(self):
        import webbrowser
        data,_=self.diff()
        out=self.src.parent/('Mapa_'+stamp())
        total,count=audit.report(data,out)
        self.log(f'{total} rutinas · {count} avisos. {out}')
        webbrowser.open((out/'Mapa.html').as_uri())

    def vault(self):
        folder=filedialog.askdirectory(title='Selecciona la raíz de tu bóveda Obsidian')
        if not folder:
            return
        root=Path(folder)
        require((root/'.obsidian').is_dir(),'Selecciona la carpeta que contiene .obsidian.')
        selected=filedialog.askdirectory(title='Selecciona una carpeta dentro de tu bóveda para las notas',initialdir=str(root))
        if not selected:
            return
        dest=Path(selected).resolve()
        require(dest.is_relative_to(root.resolve()) and '.obsidian' not in dest.relative_to(root.resolve()).parts,'Elige una carpeta de contenido de tu bóveda.')
        data,_=self.diff()
        out=dest/(self.p.stem+'_'+stamp())
        if messagebox.askyesno('Exportar notas',f'¿Copiar el código de las rutinas como notas en {out}? Comprueba los permisos de la bóveda.'):
            with tempfile.TemporaryDirectory() as tmp:
                folder=Path(tmp)/out.name
                audit.report(data,folder)
                out.mkdir(parents=True)
                for f in folder.glob('*.md'):
                    copyNew(f,out/f.name)
            self.log(out)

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
                for k in changes:
                    m=parts[k].CodeModule
                    require(data[k].strip() and not re.search(r'(?im)^\s*attribute\s+',data[k]),'Código vacío o atributos en '+k)
                    if m.CountOfLines:
                        m.DeleteLines(1,m.CountOfLines)
                    m.AddFromString(data[k].replace('\n','\r\n'))
                book.Save()
            with excel(tmp) as book:
                require(snapshot(book)==data,'Excel alteró el texto VBA. No se publica la prueba.')
            copyNew(tmp,c)
        self.c,self.hc,self.test=c,digest(c),data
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
