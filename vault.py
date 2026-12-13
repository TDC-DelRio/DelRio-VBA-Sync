# Del Río VBA Sync 0.4 · OpenAI · 2026-12-12
import json, re, hashlib, os
from datetime import datetime, timezone
from pathlib import Path
import backup
from audit import analyze
DEFAULT=['05_Proyectos','04_Biblioteca','00_General','01_Modulos','02_Formularios','03_Clases','04_Hojas','05_Rutinas','06_Dependencias','07_Versiones','08_Diagnostico']
PREFS=Path.home()/'.delrio-vault.json'

def validate(cfg):
    root=Path(cfg['root']).resolve()
    if not (root/'.obsidian').is_dir():
        raise ValueError('Selecciona la raíz de la bóveda que contiene .obsidian.')
    names=cfg['folders']
    if len(names)!=11 or len({s.casefold() for s in names})!=11:
        raise ValueError('Usa once nombres diferentes.')
    for s in names:
        if not re.fullmatch(r'[\w-][\w -]{0,59}',s) or s!=s.strip() or re.fullmatch('(?i)con|prn|aux|nul|com[1-9]|lpt[1-9]',s):
            raise ValueError('Nombre de carpeta no permitido: '+s)
    return root

def configure(parent):
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    old=json.loads(PREFS.read_text(encoding='utf8')) if PREFS.exists() else {}
    entry=filedialog.askdirectory(title='Raíz de Obsidian',initialdir=old.get('root') or str(Path.home()))
    if not entry:
        return
    root=Path(entry).resolve()
    validate(dict(root=root,folders=DEFAULT))
    existing=sorted(p.name for p in root.iterdir() if p.is_dir() and not p.name.startswith('.'))
    if str(root)!=old.get('root'):
        old={}
    w=tk.Toplevel(parent)
    w.title('Del Río · Configurar Obsidian')
    w.transient(parent)
    ttk.Label(w,text=str(root),wraplength=510).grid(row=0,columnspan=2,pady=9)
    fields=[]
    for i,key in enumerate(DEFAULT):
        ttk.Label(w,text=key.split('_')[1]).grid(row=i+1,column=0,sticky='w',padx=12)
        field=ttk.Combobox(w,values=existing if i<2 else [],width=38)
        detected=[s for s in existing if key.split('_')[1].casefold() in s.casefold()] if i<2 else []
        suggested=detected[0] if len(detected)==1 else key
        field.set(old['folders'][i] if old else suggested)
        field.grid(row=i+1,column=1,pady=3,padx=10)
        fields.append(field)
    shared=tk.BooleanVar(value=old.get('shared',True))
    ttk.Checkbutton(w,variable=shared,text='Vincular rutinas idénticas entre proyectos en Biblioteca').grid(row=12,columnspan=2,pady=6)
    result=[]
    def save():
        try:
            cfg=dict(root=str(root),folders=[f.get().strip() for f in fields],shared=shared.get())
            cfg['destinations'] = old.get('destinations', {})
            validate(cfg)
            PREFS.write_text(json.dumps(cfg),encoding='utf8')
            result.append(cfg)
            w.destroy()
        except Exception as exc:
            messagebox.showerror('Configuración',str(exc),parent=w)
    ttk.Button(w,text='Guardar configuración',command=save).grid(row=13,columnspan=2,pady=9)
    w.grab_set()
    parent.wait_window(w)
    return result[0] if result else None

def hashes(obj):
    return hashlib.sha256(json.dumps(obj,sort_keys=True,ensure_ascii=False).encode()).hexdigest()

def projectDestination(cfg, name, selected=None):
    root = validate(cfg)
    if not name or backup.slug(name) != name or re.fullmatch(
        r'(?i)con|prn|aux|nul|com[1-9]|lpt[1-9]', name
    ):
        raise ValueError('Usa un nombre estable sencillo, por ejemplo Muros.')
    saved = cfg.get('destinations', {}).get(name.casefold())
    path = Path(selected) if selected is not None else root / (saved or Path(cfg['folders'][0]) / name)
    destination = path.resolve()
    if not destination.is_relative_to(root) or destination == root:
        raise ValueError('Selecciona una carpeta dentro de la bóveda.')
    relative = destination.relative_to(root)
    if any(part.casefold() == '.obsidian' for part in relative.parts) or path.absolute() != destination:
        raise ValueError('Selecciona una carpeta de contenido sin redirecciones.')
    if destination.exists() and not destination.is_dir():
        raise ValueError('El destino debe ser una carpeta.')
    return destination


def chooseDestination(parent, cfg, name):
    from tkinter import StringVar, filedialog, messagebox, simpledialog, ttk

    suggested = projectDestination(cfg, name)

    class DestinationDialog(simpledialog.Dialog):
        def body(self, master):
            self.path = StringVar(master, value=str(suggested))
            ttk.Label(master, text=f'Carpeta exacta para {name}').pack(anchor='w')
            ttk.Label(master, textvariable=self.path, wraplength=530).pack(anchor='w', pady=8)
            ttk.Label(master, text='Puedes usar esta ruta o elegir una carpeta existente.').pack(anchor='w')
            browse = ttk.Button(master, text='Buscar carpeta…', command=self.browse)
            browse.pack(anchor='w', pady=8)
            return browse

        def browse(self):
            current = Path(self.path.get())
            initial = next(path for path in (current, *current.parents) if path.is_dir())
            selected = filedialog.askdirectory(parent=self, initialdir=str(initial), mustexist=True,
                                               title='Elige la carpeta exacta del proyecto')
            if selected:
                self.path.set(selected)

        def validate(self):
            try:
                self.result = projectDestination(cfg, name, self.path.get())
                return True
            except ValueError as exc:
                messagebox.showerror('Destino en Obsidian', str(exc), parent=self)
                return False

    return DestinationDialog(parent, title='Destino en Obsidian').result


def rememberDestination(cfg, name, destination):
    root = validate(cfg)
    cfg.setdefault('destinations', {})[name.casefold()] = projectDestination(
        cfg, name, destination
    ).relative_to(root).as_posix()
    PREFS.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding='utf8')


def prepare(cfg, name, data, types, destination=None):
    root = validate(cfg)
    dest = projectDestination(cfg, name, destination)
    _, library, *dirs = cfg['folders']
    lib=root/library/'VBA-Sync'
    sets=[{} for _ in dirs]
    def put(i,title,text):
        sets[i][name+'--'+title+'.md']=text.encode()
    nodes=analyze(data)
    keys={k:name+'--Rutina--'+k.rsplit('_',1)[0] for k in nodes}
    if len(set(s.casefold() for s in keys.values()))!=len(keys):
        raise ValueError('Revisa las declaraciones duplicadas antes de sincronizar.')
    def links(items):
        return ', '.join('[['+keys[k]+']]' for k in items) or '—'
    rows=[f'# {name}\n',f'[[{name}--Mapa]] · [[{name}--Avisos]] · [[{name}--Historial]]\n']
    for mod,body in sorted(data.items()):
        cat={1:1,3:2,2:3,100:4}[types[mod]]
        rows.append(f'- [[{name}--Componente--{mod}]]')
        refs=links(k for k,n in nodes.items() if n['mod']==mod)
        put(cat,'Componente--'+mod,f'# {mod}\n\n{refs}\n\n```vb\n{body}\n```\n')
    alerts=['# Diagnóstico estático · comprobar en Excel']
    graph=['# Posibles llamadas por nombre']
    entries={}
    for k,n in nodes.items():
        key=keys[k]
        ident=hashes(n['code'].rstrip())
        entries[key]=ident
        graph.append(f"- [[{key}]] → "+links(n['calls']))
        alerts.extend(f'- [[{key}]] · {a}' for a in n['alerts']+n['cells'])
        sets[5][key+'.md']=(f"# {n['name']}\n\n[[{name}--Componente--{n['mod']}]]\n\nDestinos {links(n['calls'])}\n\nInvocadores {links(n['refs'])}\n\n```vb\n{n['code']}```\n").encode()
    put(6,'Mapa','\n'.join(graph))
    put(8,'Avisos','\n'.join(alerts))
    history=dest/dirs[7]/(name+'--Historial.md')
    if history.resolve()!=history.absolute():
        raise ValueError('Ruta de historial redirigida.')
    text=history.read_text(encoding='utf8') if history.exists() else '# Versiones de código\n'
    version=hashes([data,types])
    if not text.rstrip().endswith(version):
        text+=f"\n- {datetime.now(timezone.utc).isoformat()} · {len(nodes)} rutinas · {version}\n"
    put(7,'Historial',text)
    tasks=[]
    matches=0
    marker='project/'+name
    if cfg['shared']:
        if lib.resolve()!=lib.absolute():
            raise ValueError('Biblioteca redirigida.')
        path=lib/'Catalogo.md'
        if path.is_symlink():
            raise ValueError('Catálogo redirigido.')
        catalog={}
        if path.exists():
            catalog=json.loads(path.read_text(encoding='utf8').split('<!--VBA-SYNC\n')[1].split('\n-->')[0])
        catalog[name]=entries
        groups={}
        for project,records in sorted(catalog.items()):
            for title,ident in records.items():
                groups.setdefault(ident,{}).setdefault(project,[]).append(title)
        lines=['# Candidatas a reutilización · código coincidente en varios proyectos']
        for ident,group in sorted(groups.items()):
            if len(group)>1:
                matches+=int(name in group)
                lines.append('- '+' · '.join('[['+key+']]' for titles in group.values() for key in titles))
        lines+=['','<!--VBA-SYNC',json.dumps(catalog,sort_keys=True),'-->']
        tasks.append((lib,{'Catalogo.md':'\n'.join(lines).encode()},'shared/catalog'))
        rows.append(f'\n[[{library}/VBA-Sync/Catalogo|Consultar biblioteca compartida]]')
    put(0,'Indice','\n'.join(rows))
    tasks.extend((dest/d,files,marker) for d,files in zip(dirs,sets))
    plans=[backup.plan(*task) for task in tasks]
    count=sum(sum(f.endswith('.md') for f in change) for change,_ in plans)
    summary=f'{dest}\n{count} notas nuevas o actualizadas · {matches} coincidencias entre proyectos'
    if cfg['shared']:
        summary+='\nCatálogo compartido: '+str(lib)
    def write():
        if [backup.plan(*task) for task in tasks]!=plans:
            raise ValueError('Cambios simultáneos en Obsidian. Vuelve a intentar.')
        for (folder,_,_), (changes,_) in reversed(list(zip(tasks,plans))):
            backup.apply(folder,changes)
    return summary,write
