# Del Río VBA Sync 0.2 | OpenAI | 2026-12-12
import re,json,subprocess,tempfile,shutil
from pathlib import Path
from collections import defaultdict
from datetime import datetime

def stampId():
    return datetime.now().strftime('%Y%m%d_%H%M%S_%f')

def analyze(data):
    nodes={}
    names=defaultdict(list)
    decl=r'^\s*(?:(?:Public|Private|Friend|Static)\s+)*(Sub|Function|Property\s+(?:Let|Get|Set))\s+(\w+)'
    for mod,body in data.items():
        current=None
        for num,line in enumerate(body.splitlines(),1):
            found=re.match(decl,line,re.I)
            if found:
                kind,name=found.groups()
                current=f'{mod}.{name}.{kind.split()[-1]}_{num}'
                names[name.lower()].append(current)
                nodes[current]=dict(name=name,mod=mod,line=num,code='',calls=[],refs=[],alerts=[],cells=[])
            if current:
                nodes[current]['code']+=line+'\n'
                if re.match(r'^\s*End\s+(Sub|Function|Property)\b',line,re.I):
                    current=None
    for key,n in nodes.items():
        same=[k for k in names[n['name'].lower()] if k.split('.')[2].split('_')[0].lower()==key.split('.')[2].split('_')[0].lower()]
        if len(same)>1:
            n['alerts'].append('Nombre repetido, revisar alcance y eventos: '+', '.join(same))
        off={}
        for i,raw in enumerate(n['code'].splitlines()[1:],n['line']+1):
            line=re.sub(r"('[^\n]*$)|(\"(?:[^\"]|\"\")*\")",lambda m:m[2] or '',raw)
            clean=re.sub(r'"[^"]*"','""',line)
            if re.match(r'^\s*(Rem\b|End\s+(Sub|Property|Function))',clean,re.I):
                continue
            def warn(msg):
                n['alerts'].append(f'L{i} · {msg}')
            for a in re.finditer(r'\b(EnableEvents|ScreenUpdating|Calculation|DisplayAlerts)\s*=\s*(\w+)',clean,re.I):
                prop,value=[x.lower() for x in a.groups()]
                if value in ('false','xlcalculationmanual','0'):
                    off[prop]=i
                else:
                    off.pop(prop,None)
            if off and re.search(r'\bExit\s+(Sub|Function|Property)\b',clean,re.I):
                warn('Salida con estado posiblemente alterado: '+', '.join(off))
            if re.search(r'On\s+Error\s+Resume\s+Next',clean,re.I):
                warn('Errores silenciados')
            if re.search(r'\b(Application\.Run|CallByName|OnTime)\b',clean,re.I):
                warn('Llamada dinámica, comprobar destino')
            # Identificación conservadora de llamadas y referencias de rangos.
            for m in re.finditer(r'(?i)\b(?:(?:Worksheets|Sheets)\s*\([^)]*\)\s*\.|\w+\.)?(?:Range|Cells)\s*\([^)]*\)',line):
                if not re.search(r'(?i)\b(Range|Cells)\s*\(',clean):
                    continue
                write=bool(re.match(r'\s*(?:\.(?:Value2?|Formula\w*)\s*)?(?:=|\.(?:Clear\w*|Delete)\b)',line[m.end():],re.I)) and not re.search(r'(?i)\b(If|While|Until|Case)\b|=',line[:m.start()])
                n['cells'].append(f'L{i} · '+('Escritura ' if write else 'Lectura/referencia ')+m[0])
                if write and n['name'].lower().endswith('_change') and 'enableevents' not in off:
                    warn('Posible reentrada del evento al escribir')
            for m in re.finditer(r'(?i)\b(?:(\w+)\.)?(\w+)\b',clean):
                mod,name=m.groups()
                candidates=[k for k in names.get(name.lower(),[]) if not mod or nodes[k]['mod'].lower()==mod.lower()]
                if not candidates and re.search(r'(?i)\bCall\s+$',clean[:m.start()]):
                    warn('Call sin resolver en el proyecto: '+m[0])
                for dest in candidates:
                    if dest==key and re.match(r'\s*=',clean[m.end():]):
                        continue
                    if dest not in n['calls']:
                        n['calls'].append(dest)
                        nodes[dest]['refs'].append(key)
        for prop,num in off.items():
            n['alerts'].append(f'L{num} · Sin restauración visible de {prop}')
    return nodes

def report(data,out):
    nodes=analyze(data)
    out.mkdir()
    template=Path(__file__).with_name('mapa.html').read_text(encoding='utf8')
    (out/'Mapa.html').write_text(template.replace('/*DATA*/',json.dumps(nodes,ensure_ascii=True).replace('<','\\u003c')),encoding='utf8')
    prefix=out.name+'__'
    def links(keys):
        return ', '.join('[['+prefix+k+'|'+k+']]' for k in keys) or '—'
    rows=['# Mapa VBA · relaciones estimadas por nombre']
    for k,n in nodes.items():
        rows.append('- '+links([k])+f" · {len(n['alerts'])} avisos")
        note=f"# {k}\n\nLlama posiblemente a {links(n['calls'])}\n\nInvocada posiblemente por {links(n['refs'])}\n\n"+'\n'.join('- '+a for a in n['alerts']+n['cells'])+'\n\n```vb\n'+n['code']+'```\n'
        (out/(prefix+k+'.md')).write_text(note,encoding='utf8')
    (out/(prefix+'Indice.md')).write_text('\n'.join(rows),encoding='utf8')
    return len(nodes),sum(len(n['alerts']) for n in nodes.values())

def push(data,repo,confirm):
    if not re.fullmatch(r'[A-Za-z0-9_-]+/[A-Za-z0-9_.-]+',repo) or repo.endswith('/..'):
        raise ValueError('Usa propietario/repositorio.')
    def run(*args,cwd=None):
        r=subprocess.run(args,cwd=cwd,capture_output=True,text=True,timeout=120)
        if r.returncode:
            raise ValueError(r.stderr or 'Falló Git o gh')
        return r.stdout.strip()
    login=run('gh','api','--hostname','github.com','user','--jq','.login')
    if repo.split('/')[0].lower()!=login.lower():
        raise ValueError(f'Cuenta activa de GitHub: {login}. Selecciona un repositorio propio o cambia de cuenta con gh auth switch.')
    meta=json.loads(run('gh','api','--hostname','github.com','repos/'+repo))
    if meta.get('visibility')!='private' or meta['full_name'].lower()!=repo.lower():
        raise ValueError('Se requiere un repositorio privado existente.')
    branch='vba-sync/'+stampId()
    if not confirm(f'Cuenta activa: {login}. ¿Enviar {len(data)} archivos .vba a github.com/{repo} en la rama nueva {branch}? Revisa antes posibles secretos.'):
        return None
    with tempfile.TemporaryDirectory() as folder:
        def git(*args):
            return run('git','-c','credential.helper=','-c','credential.helper=!gh auth git-credential',*args,cwd=folder)
        git('init')
        git('remote','add','origin','https://github.com/'+repo+'.git')
        git('fetch','--depth=1','origin',meta['default_branch'])
        git('switch','-c',branch,'FETCH_HEAD')
        dst=Path(folder)/branch.replace('/','_')
        dst.mkdir()
        for name,body in data.items():
            (dst/(name+'.vba')).write_text(body,encoding='utf8')
        git('add','--',dst.name)
        git('commit','-m','Instantánea VBA '+branch)
        git('push','origin','HEAD:refs/heads/'+branch)
    return 'https://github.com/'+repo+'/tree/'+branch
