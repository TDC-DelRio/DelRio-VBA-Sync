# Del Río VBA Sync 0.5 · OpenAI · pruebas sintéticas
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as Obj
import inventory,history,tracing,backup,json,subprocess
def test_inventory():
    with TemporaryDirectory() as tmp:
        folder=Path(tmp)/'Inventario'
        data={'Hoja1':'Private Sub Boton_Click()\nCall Dos\nEnd Sub','Modulo':'Sub Dos()\nApplication.EnableEvents = False\nEnd Sub'}
        def export(p,t):
            Path(p).write_bytes(b'\x89PNG\r\n\x1a\n')
            return True
        chart=Obj(ChartType=-4169,Name='Diagrama',Export=export,SeriesCollection=lambda:[Obj(Formula='=SERIES(,Diseño!A1:A3,Diseño!B1:B3,1)')])
        cells=Obj(SpecialCells=lambda k:Obj(Areas=[Obj(Cells=[Obj(Address='$B$2',Formula='=A1+1')])] if k==-4123 else []))
        ws=Obj(Name='Diseño',CodeName='Hoja1',ChartObjects=lambda:[Obj(Name='Seccion',Chart=chart)],Cells=cells,Shapes=[Obj(Type=12,Name='Boton'),Obj(Type=1,Name='Linea')])
        form=Obj(Type=3,Name='Formulario',Designer=Obj(Controls=[Obj(Name='Marco',Controls=[Obj(Name='Lista')])]))
        book=Obj(VBProject=Obj(VBComponents=[form]),Worksheets=[ws],Charts=[chart])
        info=inventory.capture(book,data,folder)
        assert len(info['graficos'])==2 and len(info['controles'])==1
        assert len(info['formularios']['Formulario'])==2
        assert info['formulas']['Diseño!B2']=='=A1+1'
        inventory.flow(data,info,folder)
        assert 'Diseño!A1' in (folder/'Flujo.md').read_text(encoding='utf8')
        script=(folder/'Flujo.html').read_text(encoding='utf8').split('<script>')[1].split('</script>')[0]
        subprocess.run(['node','--check'],input=script,text=True,check=True)
        changes,_=backup.plan(folder.parent/'sync',history.files(data,folder),'test')
        assert 'Inventario.json' in changes
        assert len(tracing.instructions(data,'')[0])==2 and len(tracing.instructions(data,'Dos')[0])==1
        file=folder/'trace.tsv'
        file.write_text('a\tb\tENTRA\tM\t1\t2\t0\na\tb\tENTRA\tN\t1\t2\t0\n')
        assert tracing.read(file)[1]==[('M','N')]
        assert history.suffix(Path('Muros_Rev04A.xlsm'))=='04A'
        assert history.order('9')<history.order('10')
        assert history.suffix(Path('Muros V3.1.xlsm'))=='3.1'
if __name__=='__main__':
    test_inventory()
    print('Inventario OK')
