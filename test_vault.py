# Del Río VBA Sync 0.4 · pruebas de bóveda temporal
from vault import *
from tempfile import TemporaryDirectory
def test_vault():
    with TemporaryDirectory() as folder:
        root=Path(folder).resolve()
        (root/'.obsidian').mkdir()
        cfg=dict(root=str(root),folders=DEFAULT.copy(),shared=True)
        data={'A':'Sub Test()\nCall Dos\nEnd Sub','B':'Sub Dos()\nEnd Sub','C':'','D':''}
        types=dict(A=1,B=2,C=3,D=100)
        def sync(name):
            summary,write=prepare(cfg,name,data,types)
            write()
            return summary
        sync('Muros')
        base=root/'05_Proyectos'/'Muros'
        assert len(list(base.iterdir()))==9
        assert '0 notas' in sync('Muros')
        assert '2 coincidencias' in sync('Pilas')
        data['B']='Sub Dos()\nx = 1\nEnd Sub'
        assert '1 coincidencias' in sync('Pilas')
        assert '0 notas' in sync('Pilas')
        assert len(list((base/'02_Formularios').glob('*.md')))==1
        f=next((base/'05_Rutinas').glob('*.md'))
        f.write_text('personal')
        try: sync('Muros')
        except ValueError: pass
        else: raise AssertionError()
        assert f.read_text()=='personal'
        cfg['folders'][0]='Mis proyectos'
        cfg['shared']=False
        sync('Vigas')
        assert (root/'Mis proyectos'/'Vigas'/'04_Hojas').is_dir()
        cfg['folders'][1]='../otro'
        try: validate(cfg)
        except ValueError: pass
        else: raise AssertionError()
if __name__=='__main__':
    test_vault()
    print('Bóveda OK')
