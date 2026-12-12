# Caso sintético de análisis. Nunca se ejecuta VBA.
from audit import analyze,report
from pathlib import Path
from tempfile import TemporaryDirectory
data={'Diseño':'''Private Sub Worksheet_Change(ByVal Target As Range)
Range("G24").Value = 3
Call Aplicar
End Sub''','Motor':'''Sub Aplicar()
Application.EnableEvents = False
x = Worksheets("Diseño").Cells(19, 2).Value
Call NoExiste
End Sub
Sub Doble()
End Sub''','Otro':'Sub Doble()\nEnd Sub'}
def test_audit():
    nodes=analyze(data)
    a,b,c,d=nodes.values()
    assert a['calls']==[list(nodes)[1]] and b['refs']==[list(nodes)[0]]
    assert 'G24' in a['cells'][0] and 'Lectura' in b['cells'][0]
    assert len(a['alerts'])==1 and len(b['alerts'])==2 and c['alerts'] and d['alerts']
    with TemporaryDirectory() as t:
        path=Path(t)/'Caso'
        assert report(data,path)==(4,5)
        assert len(list(path.glob('*.md')))==5
if __name__=='__main__':
    test_audit()
    print('OK')
