from manager import *
with tempfile.TemporaryDirectory() as d:
    p=Path(d)/'Muros.xlsm'
    p.write_bytes(b'base')
    c=target(p,'_Prueba')
    c.write_bytes(b'cambio')
    h=digest(p)
    hc=digest(c)
    for f in (p,c):
        old=f.read_bytes()
        f.write_bytes(b'conflicto')
        try:
            publish(p,c,h,hc)
        except ValueError:
            pass
        else:
            raise AssertionError()
        f.write_bytes(old)
    b=publish(p,c,h,hc)
    assert digest(b)==h and digest(p)==hc
    notes=p.parent/'Notas'
    index({'A':'Sub Uno()\nCall Dos\nEnd Sub','B':'Private Sub Dos()\nEnd Sub'},notes)
    assert '[[B.Dos.Sub]]' in (notes/'A.Uno.Sub.md').read_text(encoding='utf8')
    assert '[[A.Uno.Sub]]' in (notes/'B.Dos.Sub.md').read_text(encoding='utf8')
    print('OK')
