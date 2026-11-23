"""Execute canonical retry selection and terminal controller progress without CAD."""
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

HOST = str(Path(os.environ['WINDIR']) / 'System32/cscript.exe')


class RetryPolicyTests(unittest.TestCase):
    def test_pending_interrupted_and_explicit_failed_retries(self):
        source = read_source()
        names = ['HasPendingJobs', 'HasRunnableJobs', 'FailedJobRetryEnabled', 'JobEligible']
        module = '\n'.join(re.search(
            r'(?ms)^Private Function ' + name + r'\(.*?^End Function', source)[0] for name in names)
        module = module.replace('Private Function ', 'Function ')
        module = re.sub(r' As (?:String|Boolean|Object|Variant)\b', '', module)
        module = re.sub(r'(?m)^(\s*)Next \w+\s*$', r'\1Next', module)
        constants = '\n'.join('Const ' + name + ' = ' + value for name, value in re.findall(
            r'^Private Const (\w+) As \w+ = (.+)$', source, re.M)
            if name in set(re.findall(r'\b[A-Z][A-Z_]+\b', module)))
        harness = '''
Dim jobs,settings,maxJobAttempts,interruptedJobNumber,job,other,number,value
Set jobs=CreateObject("Scripting.Dictionary")
Set settings=CreateObject("Scripting.Dictionary")
maxJobAttempts=3: interruptedJobNumber=0
Set job=CreateObject("Scripting.Dictionary")
job("number")=1: job("status")=STATE_FAILED: job("attempts")=1: job("timeout")=False
jobs.Add "1",job
Check Not FailedJobRetryEnabled(),"Old INI unexpectedly enables automatic retries"
Check Not HasRunnableJobs(),"Completed failures would start another batch"
Check Not JobEligible(job,True),"A failed job is eligible without opt-in"
job("status")=STATE_PENDING
Check HasPendingJobs() And HasRunnableJobs() And JobEligible(job,False),"Pending work cannot continue"
job("status")=STATE_FAILED: interruptedJobNumber=1
Check HasRunnableJobs() And JobEligible(job,True),"Native crash recovery was disabled"
Set other=CreateObject("Scripting.Dictionary")
other("number")=2: other("status")=STATE_PENDING: other("attempts")=0: other("timeout")=False
jobs.Add "2",other
Check Not JobEligible(other,False),"Interrupted work lost priority"
interruptedJobNumber=0
Check JobEligible(other,False) And Not JobEligible(job,False),"Pending-pass selection changed"
settings("AutoRetryFailedJobs")="1"
Check FailedJobRetryEnabled() And JobEligible(job,True),"Explicit deferred retry was ignored"
jobs.Remove "2"
Check HasRunnableJobs(),"Explicit retry does not start a batch"
job("timeout")=True
Check Not HasRunnableJobs() And Not JobEligible(job,True),"Timeout protection was bypassed"
job("timeout")=False: job("attempts")=3
Check Not HasRunnableJobs() And Not JobEligible(job,True),"Persistent attempt limit was bypassed"
job("attempts")=1: job("status")=STATE_DONE
Check Not HasRunnableJobs() And Not JobEligible(job,True),"A completed drawing would be repeated"
For Each value In Array("yes","2","-1","")
    settings("AutoRetryFailedJobs")=value
    On Error Resume Next
    number=0: number=FailedJobRetryEnabled(): number=Err.Number: Err.Clear
    On Error GoTo 0
    Check number<>0,"Invalid retry setting accepted"
Next
WScript.Echo "PASS: first-pass completion, pending work, crash recovery and explicit bounded retries"
Function Setting(ByVal key,ByVal fallback)
    Setting=fallback
    If settings.Exists(key) Then
        Setting=settings(key)
    End If
End Function
Function JobTimedOut(ByVal item)
    JobTimedOut=item("timeout")
End Function
Sub Check(ByVal condition,ByVal message)
    If Not condition Then
        Err.Raise 1001,,message
    End If
End Sub
'''
        root = work_path('retry_policy')
        root.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=root) as temporary:
            script = Path(temporary) / 'eligibility.vbs'
            script.write_text('Option Explicit\n' + constants + '\n' + module + harness, 'utf16')
            result = subprocess.run([HOST, '//nologo', str(script)], capture_output=True, timeout=10)
            self.assertEqual(result.returncode, 0, (result.stdout, result.stderr))

    def test_terminal_failure_finishes_at_100_without_another_worker(self):
        source = (BASE / 'launcher.vbs').read_text('utf8')
        worker = '''Sub WorkerMain()
    Dim context,row,following
    Set context=ReadKeyValues(fso.BuildPath(sessionDir,CONTEXT_FILENAME))
    outputDir=context("Output")
    progressFile=fso.BuildPath(sessionDir,PROGRESS_FILENAME)
    If fso.FileExists(fso.BuildPath(outputDir,"called.txt")) Then
        Err.Raise 1001,,"Unexpected retry worker"
    End If
    WriteText fso.BuildPath(outputDir,"called.txt"),"1"
    row=Array("JOB","1","unused","Default","body","","1","False","False","1",STATE_DONE,"001_first","Saved","0","0","1")
    following=row: following(1)="2": following(10)=STATE_FAILED: following(11)="002_failed"
    WriteText fso.BuildPath(outputDir,CHECKPOINT_FILENAME),"STATE" & vbTab & "3" & vbCrLf & Join(row,vbTab) & vbCrLf & Join(following,vbTab) & vbCrLf
    WriteText progressFile,Time & vbTab & STATE_FAILED & vbTab & "2" & vbTab & "2" & vbTab & "1" & vbTab & "1" & vbTab & "0" & vbTab & outputDir & vbTab & "Pass finished; drawings=1/2; failed=1; automatic retries disabled." & vbCrLf
    exitCode=EXIT_GENERATION_FAILURE
    If fso.GetFileName(outputDir)="paused" Then
        row(10)=STATE_FAILED
        WriteText fso.BuildPath(outputDir,CHECKPOINT_FILENAME),"STATE" & vbTab & "3" & vbCrLf & Join(row,vbTab) & vbCrLf & Join(following,vbTab) & vbCrLf
        WriteText progressFile,Time & vbTab & STATE_PAUSED & vbTab & "2" & vbTab & "2" & vbTab & "0" & vbTab & "2" & vbTab & "0" & vbTab & outputDir & vbTab & "Committed final result; cleanup interrupted" & vbCrLf
        exitCode=EXIT_BATCH_PAUSED
    End If
    WriteWorkerResult exitCode,"Pass finished"
End Sub'''
        source = re.sub(r'(?ms)^Sub WorkerMain\(\).*?^End Sub', lambda _: worker, source)
        root = work_path('retry_policy')
        root.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=root) as temporary:
            directory = Path(temporary)
            source = source.replace('Const SHARED_LOCK_FILENAME = "SolidWorks_AirDuctDrawings.lock"',
                                    'Const SHARED_LOCK_FILENAME = "RetryTest_' + directory.name + '.lock"')
            (directory / 'launcher.vbs').write_text(source, 'utf8')
            (directory / 'generator.swp').write_bytes(b'Unused macro')
            (directory / 'input.sldprt').write_bytes(b'Unused model')
            (directory / 'generator.ini').write_text(
                'DrawingTemplate=' + str(BASE / 'templates/A4.portrait.drwdot'), 'utf16')
            for mode, summary in [('normal', 'drawings=1/2; failed=1'), ('paused', 'drawings=0/2; failed=2')]:
                with self.subTest(mode=mode):
                    output = directory / mode
                    result = subprocess.run([HOST, '//nologo', str(directory / 'launcher.vbs'),
                        '/input:' + str(directory / 'input.sldprt'), '/out:' + str(output)],
                        capture_output=True, timeout=15)
                    self.assertEqual(result.returncode, 2, (result.stdout, result.stderr))
                    log = (output / 'launcher.log').read_text('utf16')
                    self.assertIn('[100% 2/2] Pass finished; ' + summary, log)
                    self.assertEqual(log.count('; checkpoint completed='), 1, log)
                    self.assertEqual((output / 'called.txt').read_text('utf16'), '1')


if __name__ == '__main__':
    unittest.main(verbosity=2)
