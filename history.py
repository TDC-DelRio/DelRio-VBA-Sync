# Del Río VBA Sync 0.5 · OpenAI · 2026-12-12
import re,json,hashlib
from pathlib import Path
from audit import analyze

def suffix(path):
    m=re.search(r'(?i)(?:rev(?:isi[oó]n)?|v(?:er(?:si[oó]n)?)?|[ _-])[ ._-]*(\d+(?:\.\d+)*[a-z]?)$',path.stem)
    return m[1].upper() if m else ''

def order(text):
    return tuple((0,int(x)) if x.isdigit() else (1,x.lower()) for x in re.findall(r'\d+|[a-z]+',text,re.I))

def parse(text,paths):
    rows=[]
    for line in text.strip().splitlines():
        if not line.strip():continue
        rev,num,*_=line.split('|')
        rev=rev.strip().upper()
        n=int(num.strip())
        if not re.fullmatch(r'[A-Z0-9]+(?:[._-][A-Z0-9]+)*',rev) or not 1<=n<=len(paths):
            raise ValueError('Corrige revisión o índice: '+line)
        if any(order(x)==order(rev) or p==paths[n-1] for x,p in rows):
            raise ValueError('Duplicado: '+line)
        rows.append((rev,paths[n-1]))
    if not rows: raise ValueError('Lista vacía.')
    return rows

def signatures(data,info):
    result={k.rsplit('_',1)[0]:n['code'] for k,n in analyze(data).items()}
    for kind in ('formulas','controles','graficos','formularios'):
        for k,v in info[kind].items():
            result[kind+' · '+k]=json.dumps(v,sort_keys=True,ensure_ascii=False)
    return result

def changes(old,new):
    lines=[]
    for k in sorted(set(old)|set(new)):
        if old.get(k)==new.get(k):continue
        action='Nueva' if k not in old else 'Retirada' if k not in new else 'Modificada'
        lines.append('- '+action+' · '+k)
        if k.startswith('formulas · '):
            lines.append('    '+str(old.get(k,'—'))+' → '+str(new.get(k,'—')))
    return '\n'.join(lines) or 'Sin diferencias detectadas.'

def files(data,out):
    result={k+'.vba':v.encode() for k,v in data.items()}
    for p in out.iterdir():
        if p.suffix in ('.md','.json','.png','.svg'):
            result[p.name]=p.read_bytes()
    return result

def publish(git,wd,batch,log):
    # Rama dedicada. No modifica etiquetas existentes ni sobrescribe historial remoto.
    branch='refs/heads/vba-historial'
    if git('ls-remote','origin',branch):
        git('fetch','origin',branch)
        git('checkout','--detach','FETCH_HEAD')
    else:
        git('switch','--orphan','vba-historial')
    tags=[]
    for rev,items in batch:
        tag='vba-rev-'+rev
        values={k:hashlib.sha256(v).hexdigest() for k,v in items.items() if not k.endswith(('.png','.svg','.md'))}
        fingerprint=json.dumps(values,sort_keys=True)
        if git('ls-remote','origin','refs/tags/'+tag):
            git('fetch','origin','refs/tags/'+tag)
            if git('show','FETCH_HEAD:revision.json')!=fingerprint:
                raise ValueError('Etiqueta existente con contenido diferente: '+tag)
            log('Verificada '+tag)
            continue
        folder=wd/'Fuente'
        if folder.exists():
            if folder.is_symlink() or not (wd/'revision.json').is_file():
                raise ValueError('Rama histórica ajena')
            git('rm','-r','--','Fuente')
        folder.mkdir()
        for k,v in items.items():
            (folder/k).write_bytes(v)
        if (wd/'revision.json').is_symlink(): raise ValueError('Ruta redirigida')
        with (wd/'revision.json').open('w',encoding='utf8') as f:
            f.write(fingerprint)
        git('add','-f','--','Fuente','revision.json')
        git('commit','--allow-empty','-m','Revisión '+rev)
        git('tag',tag)
        tags.append('refs/tags/'+tag)
    if tags:
        git('push','--atomic','origin','HEAD:'+branch,*tags)
    log(f'Histórico: {len(tags)} etiquetas nuevas.')
