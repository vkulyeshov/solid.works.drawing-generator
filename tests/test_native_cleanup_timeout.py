"""Block an owned native cleanup call and verify saved results survive restart."""
from pathlib import Path
import argparse
import os
import subprocess
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from project_paths import REPOSITORY, external_path
from prepare_cleanup_sequence import prepare_sequence


def check(model, directory):
    directory = external_path(directory)
    prepare_sequence(model, directory, blocked=True)
    launcher = directory / 'launcher.vbs'
    source = (REPOSITORY / 'launcher.vbs').read_text('utf8')
    source = source.replace('Const SHARED_LOCK_FILENAME = "SolidWorks_AirDuctDrawings.lock"',
                            'Const SHARED_LOCK_FILENAME = "CleanupNativeTest_' + str(os.getpid()) + '.lock"')
    launcher.write_text(source, 'utf8')
    command = [str(Path(os.environ['WINDIR']) / 'System32/cscript.exe'), '//nologo', str(launcher),
               '/input:' + str(directory / 'input' / model.name), '/ini:' + str(directory / 'generator.ini'),
               '/macro:' + str(directory / 'generator.swp'), '/out:' + str(directory / 'output')]
    console = directory / 'controller-console.txt'
    with console.open('wb') as stream:
        result = subprocess.run(command, stdout=stream, stderr=subprocess.STDOUT, timeout=240)
    assert result.returncode == 2, (result.returncode, console.read_bytes())
    output = directory / 'output'
    log = (output / 'launcher.log').read_text('utf16')
    assert 'TIMEOUT cleanup exceeded 3 seconds' in log, log[-3000:]
    assert 'Terminated timed-out dedicated SolidWorks PID=' in log
    assert 'Restarting after slow cleanup; committed job results are retained.' in log
    assert 'Batch 2;' in log
    rows = [line.split('\t') for line in (output / 'generation-state.tsv').read_text('utf16').splitlines()
            if line.startswith('JOB\t')]
    assert [row[10] for row in rows] == ['FAILED', 'DONE'], rows
    assert [row[15] for row in rows] == ['1', '1'], rows
    assert 'Injected cleanup sequence failure' in rows[0][12], rows[0]
    assert 'TIMEOUT' not in rows[0][12]
    assert not (output / 'timed-out-jobs.tsv').exists()
    assert (output / 'PDF/002_cleanup_sequence.pdf').is_file()
    print('PASS: blocked native cleanup was interrupted; original failure retained; '
          'the next job produced its PDF without repeating the first attempt.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--model', type=Path, required=True)
    parser.add_argument('--work-directory', type=Path, required=True)
    arguments = parser.parse_args()
    check(arguments.model.resolve(strict=True), arguments.work_directory)
