# Del Río VBA Sync 0.5 · OpenAI · 2026-12-12
import re
from audit import analyze
LOGGER=r"""Option Explicit
' Proyecto Del Río VBA Sync | modDelRioTrace | 0.5 | 12-12-2026 | OpenAI
' Registro de diagnóstico local para copias de Excel
Public Sub DelRioTrace(ByVal stage As String, ByVal routine As String, ByVal errorCode As Long)
    On Error GoTo ManejoErrores
    Dim channel As Integer
    channel = FreeFile
    Open ThisWorkbook.FullName & ".trace.tsv" For Append As #channel
    Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & CStr(Timer) & vbTab & stage & vbTab & routine & vbTab & CStr(Application.EnableEvents) & vbTab & CStr(Application.Calculation) & vbTab & CStr(errorCode)
    Close #channel
    Exit Sub
ManejoErrores:
    On Error Resume Next
    If channel > 0 Then
        Close #channel
    End If
End Sub"""
def instructions(data,filterText):
    edits={}
    omitted=[]
    for k,n in analyze(data).items():
        if filterText and not any(x.strip().casefold() in k.casefold() for x in filterText.split(',') if x.strip()):
            continue
        lines=n['code'].splitlines()
        if len(lines)<2 or not re.match(r'^\s*End\s+(Sub|Function|Property)\b',lines[-1],re.I) or any(re.search(r'^\s*#|^\s*\d+\s|\bExit (Sub|Function|Property)\b',s,re.I) and not re.fullmatch(r"\s*Exit (Sub|Function|Property)\s*('.*)?",s,re.I) for s in lines):
            omitted.append(k)
            continue
        start=1
        while start<len(lines) and lines[start-1].rstrip().endswith('_'):
            start+=1
        if ':' in lines[start-1].split("'")[0] and ':=' not in lines[start-1]:
            omitted.append(k)
            continue
        for i,line in enumerate(lines):
            stages=[]
            if i==start: stages.append('ENTRA')
            if i==len(lines)-1 or re.match(r'^\s*Exit (Sub|Function|Property)\b',line,re.I): stages.append('SALE')
            if i and re.match(r'^\s*Application\.(EnableEvents|Calculation)\s*=',lines[i-1],re.I) and not lines[i-1].rstrip().endswith('_'):
                stages.insert(0,'ESTADO')
            if stages:
                edits.setdefault(n['mod'],[]).append((n['line']+i,'\r\n'.join(f'    Call DelRioTrace("{s}", "{k}", Err.Number)' for s in stages)))
    return edits,omitted

def read(path):
    stack=[]
    edges=[]
    rows=[]
    if path.exists():
        for line in path.read_text(encoding='mbcs' if __import__('os').name=='nt' else 'utf8',errors='replace').splitlines():
            fields=line.split('\t')
            if len(fields)!=7: continue
            _,_,event,k,*_=fields
            rows.append(line)
            if event=='ENTRA':
                if stack: edges.append((stack[-1],k))
                stack.append(k)
            elif event=='SALE' and k in stack:
                stack=stack[:len(stack)-1-stack[::-1].index(k)]
    return rows,edges,stack
