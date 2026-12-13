# Del Río VBA Sync 0.3 · prueba local con Git real y API simulada
import backup as b, tempfile, json, os
from unittest.mock import patch
from pathlib import Path
def test_backup():
    with tempfile.TemporaryDirectory() as d:
        base=Path(d).resolve()
        remote=base/'git'
        orig=b.run
        api={}
        def mock(*args,**kw):
            if args[0]=='gh':
                if args[4]=='user':
                    return '{"login":"ana"}'
                if args[4]=='user/repos':
                    assert 'private=true' in args
                    orig('git','init','--bare',str(remote))
                    api.update(full_name='ana/Muros',visibility='private',default_branch='main')
                return json.dumps(api) if api else None
            return orig(*(str(remote) if a=='https://github.com/ana/Muros.git' else a for a in args),**kw)
        data={'Modulo':'Sub Uno()\nEnd Sub'}
        def go():
            b.sync(data,base,'Muros',lambda m:True,print)
        def head():
            return orig('git','--git-dir='+str(remote),'rev-parse','main')
        with patch.object(b,'run',mock),patch.dict(os.environ,{'GIT_AUTHOR_NAME':'test','GIT_AUTHOR_EMAIL':'test@example.org','GIT_COMMITTER_NAME':'test','GIT_COMMITTER_EMAIL':'test@example.org'}):
            go()
            h=head()
            go()
            assert head()==h
            dest=base/'Muros'/'VBA-Sync'
            note=next(dest.glob('*Uno*'))
            personal=dest/'Personal.md'
            personal.write_text('propia')
            data['Modulo']="' comentario\nSub Uno()\nx=2\nEnd Sub"
            go()
            assert h!=head() and 'x=2' in note.read_text(encoding='utf8') and personal.read_text()=='propia'
            h=head()
            note.write_text('manual')
            try: go()
            except ValueError as e: assert 'manual' in str(e)
            else: raise AssertionError
            assert head()==h and note.read_text()=='manual'
            import vault
            (base/'.obsidian').mkdir()
            cfg=dict(root=str(base),folders=vault.DEFAULT,shared=True)
            structure=vault.prepare(cfg,'Muros',data,{'Modulo':1})
            b.sync(data,base,'Muros',lambda m: True,print,structure)
            assert (base/'05_Proyectos'/'Muros'/'00_General'/'Muros--Indice.md').exists()
            assert head()==h
            batch=[('01',{'M.vba':b'same','Inventario.json':b'{"formula":"=1"}'}),('02',{'M.vba':b'same','Inventario.json':b'{"formula":"=2"}'}),('03',{'M.vba':b'same','Inventario.json':b'{"formula":"=2"}'})]
            for repeat in range(2):
                b.sync(data,base,'Muros',lambda m:True,print,('test',lambda repo:None),batch=batch)
                assert len(orig('git','--git-dir='+str(remote),'tag').splitlines())==3
                assert orig('git','--git-dir='+str(remote),'rev-list','--count','vba-historial')=='3'
                assert head()==h
            api['visibility']='public'
            try: go()
            except ValueError as e: assert 'público' in str(e)
            else: raise AssertionError
if __name__=='__main__':
    test_backup()
