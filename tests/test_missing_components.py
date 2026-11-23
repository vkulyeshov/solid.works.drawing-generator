"""Exercise missing-component source, Pack and Go status and resume policies."""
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


class MissingComponentTests(unittest.TestCase):
    def test_sources_statuses_and_queued_files(self):
        source = read_source()
        names = ['SnapshotSourceFiles', 'ValidateSnapshotResults', 'CheckpointModelAvailable']
        module = '\n'.join(re.search(r'(?ms)^Private (?:Function|Sub) ' + name +
            r'\(.*?^End (?:Function|Sub)', source)[0] for name in names)
        module = module.replace('Private Function ', 'Function ').replace('Private Sub ', 'Sub ')
        module = re.sub(r' As (?:Variant|String|Object|Long|Boolean)\b', '', module)
        module = re.sub(r'(?m)^(\s*)Next \w+\s*$', r'\1Next', module)
        wanted = set(re.findall(r'\b[A-Z][A-Z_]+\b', module))
        constants = '\n'.join('Const ' + name + ' = ' + value for name, value in re.findall(
            r'^Private Const (\w+) As \w+ = (.+)$', source, re.M) if name in wanted)
        harness = r'''
Dim fs,runDir,snapshotPath,part,missing,selected,number,job,warnings,logs
Set fs=CreateObject("Scripting.FileSystemObject")
runDir=fs.GetParentFolderName(WScript.ScriptFullName)
snapshotPath=fs.BuildPath(runDir,"assembly.sldasm")
part=fs.BuildPath(runDir,"part.sldprt")
missing=fs.BuildPath(runDir,"missing.sldprt")
fs.CreateTextFile(snapshotPath).Close
fs.CreateTextFile(part).Close
warnings="": logs=""
selected=SnapshotSourceFiles(Array(snapshotPath,missing,part),snapshotPath)
Check UBound(selected)=1,"The missing source entered the backup/restore list"
Check selected(0)=snapshotPath And selected(1)=part,"Available source order changed"
Check InStr(warnings,missing)>0,"The missing source path was not logged"
ValidateSnapshotResults Array(0,4,0),Array(snapshotPath,"",part)
Check InStr(logs,"index=1; status=4")>0,"The skipped Pack and Go result was not logged"
On Error Resume Next
ValidateSnapshotResults Array(0,3,4),Array(snapshotPath,"",part)
number=Err.Number: Err.Clear
On Error GoTo 0
Check number=vbObjectError+ERR_PACK_STATUS,"A save error for an available part was hidden"
On Error Resume Next
ValidateSnapshotResults Array(0),Array(snapshotPath,"",part)
number=Err.Number: Err.Clear
On Error GoTo 0
Check number=vbObjectError+ERR_PACK_RESULT,"An ambiguous result array was accepted"
Set job=CreateObject("Scripting.Dictionary")
job("path")=missing: job("out")="002_missing"
Check Not CheckpointModelAvailable(job),"A missing queued file was retained"
Check InStr(warnings,"job=002_missing")>0,"The skipped queued job was not identified"
job("path")=part
Check CheckpointModelAvailable(job),"An available queued file was skipped"
fs.CreateFolder fs.BuildPath(runDir,"other")
fs.CreateTextFile(fs.BuildPath(runDir,"other\part.sldprt")).Close
On Error Resume Next
selected=SnapshotSourceFiles(Array(snapshotPath,part,fs.BuildPath(runDir,"other\part.sldprt")),snapshotPath)
number=Err.Number: Err.Clear
On Error GoTo 0
Check number=vbObjectError+ERR_DEPENDENCY_COLLISION,"Available duplicate filenames became ambiguous"
selected=SnapshotSourceFiles(Array(snapshotPath,part,fs.BuildPath(runDir,"absent\part.sldprt")),snapshotPath)
Check UBound(selected)=1,"A missing duplicate name blocked an available component"
fs.DeleteFile snapshotPath
On Error Resume Next
selected=SnapshotSourceFiles(Array(snapshotPath,part),snapshotPath)
number=Err.Number: Err.Clear
On Error GoTo 0
Check number=vbObjectError+ERR_DEPENDENCY_MISSING,"The missing input model was silently ignored"
job("path")=snapshotPath
On Error Resume Next
number=CheckpointModelAvailable(job): number=Err.Number: Err.Clear
On Error GoTo 0
Check number=vbObjectError+ERR_SNAPSHOT_MISSING,"The missing root snapshot was silently ignored"
WScript.Echo "PASS: missing dependencies logged and skipped; available-file failures remain visible"
Sub Warn(ByVal message)
    warnings=warnings & vbCrLf & message
End Sub
Sub Log(ByVal message)
    logs=logs & vbCrLf & message
End Sub
Sub Check(ByVal condition,ByVal message)
    If Not condition Then
        Err.Raise 1001,,message
    End If
End Sub
'''
        root = work_path('missing_components')
        root.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=root) as temporary:
            script = Path(temporary) / 'missing.vbs'
            script.write_text('Option Explicit\n' + constants + '\n' + module + harness, 'ascii')
            result = subprocess.run([str(Path(os.environ['WINDIR']) / 'System32/cscript.exe'),
                '//nologo', str(script)], capture_output=True, timeout=15)
            self.assertEqual(result.returncode, 0, (result.stdout, result.stderr))

    def test_missing_files_are_filtered_before_opening_or_retrying_jobs(self):
        source = read_source()
        load = re.search(r'(?ms)^Private Sub LoadCheckpoint\(\).*?^End Sub', source)[0]
        self.assertLess(load.index('If CheckpointModelAvailable(j) Then'),
                        load.index('jobs.Add CStr(j("number")), j'))
        main = re.search(r'(?ms)^Public Sub main\(\).*?^End Sub', source)[0]
        self.assertLess(main.index('If Not CheckpointModelAvailable(job) Then'),
                        main.index('ElseIf JobEligible(job, retryBatch) Then'))
        make = re.search(r'(?ms)^Private Function MakeSnapshot\(.*?^End Function', source)[0]
        self.assertIn('For Each n In availableNames', make)
        self.assertEqual(make.count('RestoreSnapshotSources availableNames'), 2)


if __name__ == '__main__':
    unittest.main(verbosity=2)
