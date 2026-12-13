# Del Río VBA Sync 0.3 | OpenAI | 2026-12-12
import subprocess, tempfile, json, re, hashlib, os, unicodedata
from pathlib import Path
from audit import analyze

def slug(text):
    asciiName=unicodedata.normalize('NFKD',text).encode('ascii','ignore').decode()
    return re.sub('[^a-zA-Z0-9_-]+','-',asciiName).strip('-_')[:72]

def notes(data,name,repo):
    nodes=analyze(data)
    keys={k:name+'--'+k.rsplit('_',1)[0] for k in nodes}
    if len(set(x.lower() for x in keys.values()))!=len(keys):
        raise ValueError('Rutinas duplicadas dentro del mismo módulo. Revisa el mapa.')
    def links(items):
        return ', '.join('[['+keys[k]+']]' for k in items) or '—'
    files={}
    rows=[f'# {name} · VBA\n\n[Repositorio](https://github.com/{repo})\n']
    for k,n in nodes.items():
        rows.append('- '+links([k]))
        files[keys[k]+'.md']=(f"# {n['mod']} · {n['name']}\n\n[[{name}--Indice]]\n\nPosibles llamadas {links(n['calls'])}\n\nPosibles invocadores {links(n['refs'])}\n\n```vb\n{n['code']}```\n").encode()
    files[name+'--Indice.md']='\n'.join(rows).encode()
    for mod,code in data.items():
        files[name+'--Modulo--'+mod+'.md']=f'# {mod}\n\n[[{name}--Indice]]\n\n```vb\n{code}\n```\n'.encode()
    return files

def plan(folder,files,repo):
    manifest=folder/'vba-sync.json'
    if folder.resolve()!=folder.absolute() or manifest.is_symlink():
        raise ValueError('Ruta redirigida: '+str(folder))
    old={}
    if manifest.exists():
        record=json.loads(manifest.read_text(encoding='utf8'))
        if record['repo'].lower()!=repo.lower():
            raise ValueError('Este destino pertenece a otro proyecto.')
        old=record['hashes']
    changes={}
    retired=[]
    hashes={}
    for key in sorted(set(files)|set(old)):
        if not re.fullmatch(r'[\w .-]+\.(?:md|vba|png|svg|json)',key) or key.startswith('.'):
            raise ValueError('Nombre no válido: '+key)
        path=folder/key
        if path.is_symlink():
            raise ValueError('Enlace inesperado: '+str(path))
        actual=hashlib.sha256(path.read_bytes()).hexdigest() if path.exists() else None
        new=hashlib.sha256(files[key]).hexdigest() if key in files else None
        if actual and actual not in (old.get(key),new):
            raise ValueError('Cambio manual o archivo ajeno. Guarda tu edición aparte y revisa '+str(path))
        if new:
            hashes[key]=new
            if actual!=new:
                changes[key]=files[key]
        elif actual:
            retired.append(key)
            hashes[key]=actual
    meta=json.dumps(dict(repo=repo,hashes=hashes,retired=retired),sort_keys=True,indent=2).encode()
    if not manifest.exists() or manifest.read_bytes()!=meta:
        changes[manifest.name]=meta
    return changes,retired

def apply(folder,changes):
    folder.mkdir(parents=True,exist_ok=True)
    for key,content in changes.items():
        with tempfile.NamedTemporaryFile(dir=folder,delete=False) as f:
            f.write(content)
        os.replace(f.name,folder/key)

def run(*args,cwd=None,missing=False):
    result=subprocess.run(args,cwd=cwd,capture_output=True,encoding='utf8',errors='replace',timeout=150)
    if result.returncode:
        if missing and 'HTTP 404' in result.stderr:
            return None
        raise ValueError(result.stderr or 'Comprueba Git, gh y la cuenta activa.')
    return result.stdout.strip()

def sync(data,root,name,confirm,log,structured=None,extra=None,batch=None):
    if slug(name)!=name or not name or re.fullmatch('(?i)con|prn|aux|nul|com[0-9]|lpt[0-9]',name):
        raise ValueError('Nombre de proyecto inválido. Usa letras ASCII, números, guiones y guion bajo.')
    if not data or not any(c.strip() for c in data.values()):
        raise ValueError('No hay código para respaldar.')
    def api(endpoint,*args,missing=False):
        result=run('gh','api','--hostname','github.com',endpoint,*args,missing=missing)
        return json.loads(result) if result is not None else None
    user=api('user')['login']
    repo=user+'/'+name
    def check():
        meta=api('repos/'+repo,missing=True)
        if meta and (meta['visibility']!='private' or meta['full_name'].lower()!=repo.lower()):
            raise ValueError('Repositorio público o propietario diferente. Operación detenida.')
        return meta
    meta=check()
    if structured:
        dest,saveNotes=structured
        retired=[]
    else:
        dest=root.resolve()/name/'VBA-Sync'
        md=notes(data,name,repo)
        local,retired=plan(dest,md,repo)
    if not confirm(f"Cuenta: {user}\nGitHub: {'Actualizar' if meta else 'Crear privado'} {repo}\nObsidian: {dest}\n{len(data)} módulos completos. Se conservan notas retiradas.\n¿Respaldar? Revisa código, fórmulas, imágenes y controles por si contienen datos privados."):
        return
    if not meta:
        api('user/repos','-f','name='+name,'-F','private=true','-F','auto_init=true')
        meta=check()
        if not meta:
            raise ValueError('Repositorio pendiente de inicialización. Reintenta.')
    with tempfile.TemporaryDirectory() as tmp:
        wd=Path(tmp).resolve()
        def git(*args):
            return run('git','-c','credential.helper=','-c','credential.helper=!gh auth git-credential','-c','core.autocrlf=false',*args,cwd=wd)
        branch=meta['default_branch']
        git('init','-q')
        git('remote','add','origin','https://github.com/'+repo+'.git')
        if git('ls-remote','--heads','origin'):
            git('fetch','--depth=1','origin','refs/heads/'+branch)
            git('checkout','--detach','FETCH_HEAD')
        if batch:
            import history
            if not check() or api('user')['login']!=user:
                raise ValueError('Cambió la cuenta o la visibilidad.')
            history.publish(git,wd,batch,log)
            saveNotes(repo)
            log('Histórico en https://github.com/'+repo+'/tree/vba-historial')
            return
        folder=wd/'VBA-Sync'
        changes,obsolete=plan(folder,{k+'.vba':v.encode() for k,v in data.items()} | (extra or {}),repo)
        if changes:
            apply(folder,changes)
            git('add','-f','--','VBA-Sync')
            git('commit','-m','Respaldo VBA · '+name)
            if not check() or api('user')['login']!=user:
                raise ValueError('Cambió la cuenta o el repositorio.')
            git('push','origin','HEAD:refs/heads/'+branch)
        log('GitHub '+('actualizado' if changes else 'sin cambios')+' · https://github.com/'+repo)
        if obsolete:
            log('Módulos retirados conservados: '+', '.join(obsolete))
    if structured:
        saveNotes()
        log('Obsidian · '+dest)
        return
    if plan(dest,md,repo)[0]!=local:
        raise ValueError('Obsidian cambió durante el envío. Reintenta.')
    apply(dest,local)
    log('Obsidian '+('actualizado' if local else 'sin cambios')+' · '+str(dest))
