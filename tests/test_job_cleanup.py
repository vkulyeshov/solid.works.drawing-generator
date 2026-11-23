"""Exercise canonical cleanup ordering, ownership and clock transitions in WSH."""
from pathlib import Path
import os
import re
import subprocess
import sys
import tempfile
import unittest

sys.dont_write_bytecode = True
BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE / 'tools'))
from project_paths import work_path
from vba_sources import read_source


class JobCleanupTests(unittest.TestCase):
    def test_document_ownership_order_and_reference_release(self):
        source = read_source()
        module = (BASE / 'modules/job_cleanup.bas').read_text('utf8')
        names = sorted(set(re.findall(r'Set (\w+) = Nothing', re.search(
            r'(?ms)Private Sub ReleaseJobReferences\(\).*?End Sub', module)[0])))
        module = re.sub(r'^Attribute .*\n|^Option Explicit\n', '', module, flags=re.M)
        module = module.replace('Private ', '').replace(' As New Collection', '')
        module = re.sub(r' As (?:SldWorks\.\w+|Collection|String|Double|Long|Variant|Object)\b', '', module)
        module = re.sub(r'(?m)^(\s*)Next \w+\s*$', r'\1Next', module)
        module = module.replace('Sub CloseSnapshots()\n', 'Sub CloseSnapshots()\n'
                                '    Set assemblies=CreateObject("Scripting.Dictionary")\n'
                                '    Set parts=CreateObject("Scripting.Dictionary")\n')
        for collection in ['assemblies', 'parts']:
            module = module.replace(collection + '.Add title', collection + '.Add ' + collection + '.Count+1,title')
            module = module.replace(' In ' + collection + '\n', ' In ' + collection + '.Items\n')
        for variable in ['started', 'released']:
            module = module.replace('Format$(PlanarElapsedSeconds(' + variable + '), CLEANUP_SECONDS_FORMAT)',
                                    'CStr(PlanarElapsedSeconds(' + variable + '))')
        wanted = set(re.findall(r'\b[A-Z][A-Z_]+\b', module))
        constants = ['Const ' + name + ' = ' + value for name, value in re.findall(
            r'^Private Const (\w+) As \w+ = (.+)$', source, re.M) if name in wanted]
        declarations = 'Dim ' + ','.join(names + ['sw', 'runDir', 'cleanupDrawingTitle',
            'coordinateRegion', 'coordinateSourceOrigin', 'warnings', 'logs', 'planarTextMetricCache', 'cleanupDetailsActive']) + '\n'
        harness = '''
Class FakeDocument
    Public path,title,kind,broken
    Function GetPathName()
        If broken Then
            Err.Raise 1001,,"Disconnected test document"
        End If
        GetPathName=path
    End Function
    Function GetTitle()
        GetTitle=title
    End Function
    Function GetType()
        GetType=kind
    End Function
End Class
Class FakeApplication
    Public documents,closes,enumerations,failClose
    Function GetDocuments()
        enumerations=enumerations+1
        GetDocuments=documents
    End Function
    Sub CloseDoc(ByVal title)
        Check Len(title)>0,"An empty title could close an unrelated active document"
        Check currentDrawing Is Nothing,"The drawing COM handle was retained during CloseDoc"
        Check coordinateSourceView Is Nothing,"A view COM handle was retained during CloseDoc"
        closes.Add closes.Count+1,title
        If title=failClose Then
            Err.Raise 1002,,"Injected CloseDoc error"
        End If
    End Sub
End Class
Function Document(ByVal path,ByVal title,ByVal kind)
    Dim value
    Set value=New FakeDocument
    value.path=path: value.title=title: value.kind=kind
    Set Document=value
End Function
Function PlanarElapsedSeconds(ByVal value)
    PlanarElapsedSeconds=Timer-value
End Function
Sub Log(ByVal message)
    logs.Add logs.Count+1,message
End Sub
Sub Warn(ByVal message)
    warnings=warnings+1
    Log message
End Sub
Sub Check(ByVal condition,ByVal message)
    If Not condition Then
        Err.Raise 1003,,message
    End If
End Sub
Dim source,part,assembly,foreign,unsaved,stale,secondPart,job,name
runDir="C:\\run\\output"
Set sw=New FakeApplication
Set sw.closes=CreateObject("Scripting.Dictionary")
Set logs=CreateObject("Scripting.Dictionary")
Set planarTextMetricCache=CreateObject("Scripting.Dictionary")
planarTextMetricCache.Add "font-width",1
Set source=Document("C:\\source\\source.sldasm","user source",SW_DOC_ASSEMBLY)
Set part=Document(runDir & "\\Models\\part.sldprt","part",SW_DOC_PART)
Set assembly=Document(runDir & "\\Models\\assembly.sldasm","assembly",SW_DOC_ASSEMBLY)
Set foreign=Document(runDir & "\\ModelsElse\\foreign.sldprt","foreign",SW_DOC_PART)
Set unsaved=Document("","unsaved",SW_DOC_PART)
Set stale=Document("","stale",SW_DOC_PART): stale.broken=True
Set secondPart=Document(LCase(runDir & "\\Models\\second.sldprt"),"second",SW_DOC_PART)
sw.documents=Array(source,part,assembly,foreign,unsaved,stale,secondPart)
sw.failClose="part"
Set currentDrawing=CreateObject("Scripting.Dictionary")
Set coordinateSourceView=CreateObject("Scripting.Dictionary")
cleanupDrawingTitle="owned drawing"
Dim ownedDrawing
Set ownedDrawing=Document("","owned drawing",3)
CacheCleanupDrawingTitle ownedDrawing
Check cleanupDrawingTitle="owned drawing","The actual drawing title was not captured"
Set job=CreateObject("Scripting.Dictionary"): job.Add "out","001_fixture"
FinishJobCleanup job
Check sw.enumerations=1,"Snapshot closure enumerated COM documents more than once"
Check sw.closes.Count=4,"An owned document was missed or an unrelated document was closed"
Check sw.closes(1)="owned drawing" And sw.closes(2)="assembly","Drawing/assembly/part close ordering changed"
Check sw.closes(3)="part" And sw.closes(4)="second","A close error prevented later owned parts from closing"
Check warnings=2,"Invalid pointers and CloseDoc errors were not reported"
Check cleanupDrawingTitle="","A closed drawing title leaked to the next job"
Check planarTextMetricCache.Count=1,"Cleanup discarded reusable plain font metrics"
CloseCleanupDocument "","drawing"
Check sw.closes.Count=4,"An empty close title was submitted to SolidWorks"
WScript.Echo "PASS: ownership, single enumeration, COM release, close ordering, invalid pointers and continued cleanup"
'''
        root = work_path('job_cleanup/unit')
        root.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=root) as directory:
            script = Path(directory) / 'cleanup.vbs'
            script.write_text('Option Explicit\n' + declarations + '\n'.join(constants) + '\n' + module + harness, 'utf16')
            result = subprocess.run([str(Path(os.environ['WINDIR']) / 'System32/cscript.exe'),
                                     '//nologo', str(script)], capture_output=True, timeout=15)
            self.assertEqual(result.returncode, 0, (result.stdout, result.stderr))
            self.assertIn(b'PASS:', result.stdout, (result.stdout, result.stderr))

    def test_caller_closes_documents_after_job_scope_and_no_failure_rebuild(self):
        source = read_source()
        process = re.search(r'(?ms)^Private Sub ProcessJob\(.*?^End Sub', source)[0]
        failure = process.split('\nFailed:\n', 1)[1]
        self.assertNotIn('ShowConfiguration2', failure)
        self.assertNotIn('CloseDoc', failure)
        self.assertLess(failure.index('SaveCheckpoint'), failure.index('WriteFailedJobs'))
        self.assertLess(failure.index('WriteFailedJobs'), failure.index('Log "FAIL '))
        self.assertIn('ProcessJob job\n', source)
        main = re.search(r'(?ms)^Public Sub main\(\).*?^End Sub', source)[0]
        self.assertLess(main.index('ProcessJob job\n'), main.index('FinishJobCleanup job\n'))
        for name in ['CLEANUP_BEGIN_PREFIX', 'CLEANUP_END_PREFIX']:
            expected = re.search(r'^Private Const ' + name + r' As String = (.+)$', source, re.M)[1]
            launcher = (BASE / 'launcher.vbs').read_text('utf8')
            self.assertIn('Const ' + name + ' = ' + expected, launcher)


if __name__ == '__main__':
    unittest.main(verbosity=2)
