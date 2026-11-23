"""Prepare copied native success/failure sequences and optional blocked cleanup."""
from pathlib import Path
import argparse
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from project_paths import external_path
from rebuild_native import rebuild
from vba_sources import read_source
from prepare_model_test import prepare


def prepare_sequence(model, directory, blocked=False):
    directory = external_path(directory)
    prepare(model, directory, overrides=['MaxJobAttempts=1', 'JobsPerBatch=8',
                                        'CleanupTimeoutSeconds=3' if blocked else 'CleanupTimeoutSeconds=15'])
    source = read_source()
    count, failed_job = (2, 1) if blocked else (3, 2)
    declarations = '''
Private Const CLEANUP_TEST_JOB_COUNT As Long = %d
Private Const CLEANUP_TEST_FAILED_JOB As Long = %d
Private Const CLEANUP_TEST_ERROR As Long = 1101
''' % (count, failed_job)
    source = source.replace('Option Explicit\n', 'Option Explicit\n' + declarations, 1)
    marker = '        SelectPlan\n'
    assert source.count(marker) == 1
    plan = '''        SelectPlan
        Dim cleanupTestPlan As Object, cleanupTestOriginal As Object, cleanupTestJob As Object
        Dim cleanupTestIndex As Long, cleanupTestField As Variant
        Set cleanupTestOriginal = jobs("1")
        Set cleanupTestPlan = CreateObject("Scripting.Dictionary")
        For cleanupTestIndex = 1 To CLEANUP_TEST_JOB_COUNT
            Set cleanupTestJob = CreateObject("Scripting.Dictionary")
            For Each cleanupTestField In cleanupTestOriginal.Keys
                cleanupTestJob.Add CStr(cleanupTestField), cleanupTestOriginal(cleanupTestField)
            Next cleanupTestField
            cleanupTestJob("number") = cleanupTestIndex
            cleanupTestJob("out") = Format$(cleanupTestIndex, JOB_NUMBER_FORMAT) & "_cleanup_sequence"
            cleanupTestPlan.Add CStr(cleanupTestIndex), cleanupTestJob
        Next cleanupTestIndex
        Set jobs = cleanupTestPlan
'''
    source = source.replace(marker, plan, 1)
    marker = '    JobStage j, "Saving drawing"\n'
    assert source.count(marker) == 1
    source = source.replace(marker, marker + '''    If CLng(j("number")) = CLEANUP_TEST_FAILED_JOB Then
        Err.Raise vbObjectError + CLEANUP_TEST_ERROR, , "Injected cleanup sequence failure"
    End If
''', 1)
    if blocked:
        declarations = '''
#If VBA7 Then
Private Declare PtrSafe Sub CleanupProbeSleep Lib "kernel32" Alias "Sleep" (ByVal milliseconds As Long)
#Else
Private Declare Sub CleanupProbeSleep Lib "kernel32" Alias "Sleep" (ByVal milliseconds As Long)
#End If
Private Const CLEANUP_TEST_BLOCK_MILLISECONDS As Long = 60000
'''
        source = source.replace('Option Explicit\n', 'Option Explicit\n' + declarations, 1)
        marker = '    sw.CloseDoc title\n'
        assert source.count(marker) == 1
        source = source.replace(marker, '''    If jobNumber = CLEANUP_TEST_FAILED_JOB Then
        CleanupProbeSleep CLEANUP_TEST_BLOCK_MILLISECONDS
    End If
''' + marker, 1)
    probe = directory / 'cleanup-sequence.bas'
    probe.write_text(source, 'utf8')
    rebuild(probe, directory / 'generator.swp')
    print('Prepared cleanup sequence:', directory)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--model', type=Path, required=True)
    parser.add_argument('--work-directory', type=Path, required=True)
    parser.add_argument('--blocked', action='store_true')
    arguments = parser.parse_args()
    prepare_sequence(arguments.model.resolve(strict=True), arguments.work_directory, arguments.blocked)
