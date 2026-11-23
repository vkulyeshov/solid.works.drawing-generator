"""Fault-inject post-commit cleanup into the real controller without starting CAD."""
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

WORKER = '''Sub WorkerMain()
    Dim context,count,mode,row,following,status,message,code,progress
    Set context=ReadKeyValues(fso.BuildPath(sessionDir,CONTEXT_FILENAME))
    outputDir=context("Output")
    progressFile=fso.BuildPath(sessionDir,PROGRESS_FILENAME)
    mode=fso.GetFileName(outputDir)
    count=0
    If fso.FileExists(fso.BuildPath(outputDir,"calls.txt")) Then
        count=CLng(ReadUnicode(fso.BuildPath(outputDir,"calls.txt")))
    End If
    count=count+1
    WriteText fso.BuildPath(outputDir,"calls.txt"),CStr(count)
    status=STATE_DONE: message="OK 001_first"
    If mode="failed" Then
        status=STATE_FAILED: message="FAIL 001_first | original geometry error"
    End If
    row=Array("JOB","1","unused","Default","body","","1","False","False","1",status,"001_first","original geometry error","0","0","1")
    If status=STATE_DONE Then
        EnsureFolder fso.BuildPath(outputDir,DRAWINGS_DIRECTORY)
        EnsureFolder fso.BuildPath(outputDir,PDF_DIRECTORY)
        WriteText fso.BuildPath(fso.BuildPath(outputDir,DRAWINGS_DIRECTORY),"001_first" & DRAWING_EXTENSION),"drawing"
        WriteText fso.BuildPath(fso.BuildPath(outputDir,PDF_DIRECTORY),"001_first" & PDF_EXTENSION),"pdf"
        row(CHECKPOINT_DRAWING_BYTES_FIELD)=CStr(fso.GetFile(fso.BuildPath(fso.BuildPath(outputDir,DRAWINGS_DIRECTORY),"001_first" & DRAWING_EXTENSION)).Size)
        row(CHECKPOINT_PDF_BYTES_FIELD)=CStr(fso.GetFile(fso.BuildPath(fso.BuildPath(outputDir,PDF_DIRECTORY),"001_first" & PDF_EXTENSION)).Size)
    End If
    following=Array("JOB","2","unused","Default","body","","1","False","False","1","PENDING","002_next","Queued","0","0","0")
    If count>1 Then
        following(CHECKPOINT_STATUS_FIELD)=STATE_DONE
        following(CHECKPOINT_ATTEMPTS_FIELD)="1"
    End If
    WriteText fso.BuildPath(outputDir,CHECKPOINT_FILENAME),"STATE" & vbTab & "3" & vbCrLf & Join(row,vbTab) & vbCrLf & Join(following,vbTab) & vbCrLf
    If count=1 Then
        WriteText progressFile,Time & vbTab & STATE_RUNNING & vbTab & "1" & vbTab & "2" & vbTab & "1" & vbTab & "0" & vbTab & "0" & vbTab & outputDir & vbTab & message & vbCrLf
        If mode="cleared" Then
            SetProgressCleanupEnd
            WScript.Sleep 1500
        Else
            WScript.Sleep 20000
        End If
    End If
    code=EXIT_SUCCESS: status=STATE_COMPLETE
    If mode="failed" Then
        code=EXIT_GENERATION_FAILURE: status=STATE_FAILED
    End If
    Set progress=fso.OpenTextFile(progressFile,FILE_FOR_APPENDING,True,FILE_UNICODE)
    progress.WriteLine Time & vbTab & status & vbTab & "2" & vbTab & "2" & vbTab & "2" & vbTab & "0" & vbTab & "0" & vbTab & outputDir & vbTab & "Injected completion"
    progress.Close
    WriteWorkerResult code,"Injected completion"
    exitCode=code
End Sub

Sub SetProgressCleanupEnd()
    Dim progress
    Set progress=fso.OpenTextFile(progressFile,FILE_FOR_APPENDING,True,FILE_UNICODE)
    progress.WriteLine Time & vbTab & STATE_RUNNING & vbTab & "1" & vbTab & "2" & vbTab & "1" & vbTab & "0" & vbTab & "0" & vbTab & outputDir & vbTab & CLEANUP_END_PREFIX & "001_first"
    progress.Close
End Sub
'''


class CleanupRecoveryTests(unittest.TestCase):
    def test_committed_results_survive_cleanup_restart_and_next_job_runs(self):
        root = work_path('cleanup_recovery/unit')
        root.mkdir(parents=True, exist_ok=True)
        for mode, code, calls in [('done', 0, 2), ('failed', 2, 2), ('cleared', 0, 1)]:
            with self.subTest(mode=mode), tempfile.TemporaryDirectory(dir=root) as temporary:
                directory = Path(temporary)
                source = (BASE / 'launcher.vbs').read_text('utf8')
                source = source.replace('Const SHARED_LOCK_FILENAME = "SolidWorks_AirDuctDrawings.lock"',
                                        'Const SHARED_LOCK_FILENAME = "CleanupTest_' + directory.name + '.lock"')
                source = re.sub(r'(?ms)^Sub WorkerMain\(\).*?^End Sub', lambda _: WORKER, source)
                source = re.sub(r'(?ms)^Function TerminateTimedOutBackground\(\).*?^End Function',
                    'Function TerminateTimedOutBackground()\n    TerminateTimedOutBackground=True\nEnd Function', source)
                (directory / 'launcher.vbs').write_text(source, 'utf8')
                (directory / 'generator.swp').write_bytes(b'Unused test macro')
                (directory / 'input.sldprt').write_bytes(b'Unused test input')
                (directory / 'generator.ini').write_text('JobTimeoutSeconds=0\nStartupTimeoutSeconds=10\n'
                    'CleanupTimeoutSeconds=1\nDrawingTemplate=' + str(BASE / 'templates/A4.portrait.drwdot'), 'utf16')
                output = directory / mode
                result = subprocess.run([str(Path(os.environ['WINDIR']) / 'System32/cscript.exe'), '//nologo',
                    str(directory / 'launcher.vbs'), '/input:' + str(directory / 'input.sldprt'),
                    '/out:' + str(output)], capture_output=True, timeout=15)
                self.assertEqual(result.returncode, code, (result.stdout, result.stderr))
                self.assertEqual((output / 'calls.txt').read_text('utf16'), str(calls))
                rows = [line.split('\t') for line in (output / 'generation-state.tsv').read_text('utf16').splitlines()
                        if line.startswith('JOB\t')]
                self.assertEqual(rows[0][10], 'FAILED' if mode == 'failed' else 'DONE')
                self.assertEqual(rows[0][15], '1')
                self.assertEqual(rows[0][12], 'original geometry error')
                self.assertFalse((output / 'timed-out-jobs.tsv').exists())
                if mode != 'cleared':
                    self.assertEqual(rows[1][10], 'DONE')
                    self.assertEqual(rows[1][15], '1')
                    self.assertIn('Restarting after slow cleanup', (output / 'launcher.log').read_text('utf16'))


if __name__ == '__main__':
    unittest.main(verbosity=2)
