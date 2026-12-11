"""Create the app environment and run the local entry point."""
from pathlib import Path
from datetime import datetime
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.request
import venv
import webbrowser

ROOT = Path(__file__).resolve().parent

def main():
    os.chdir(ROOT)
    logs = ROOT / 'logs'
    logs.mkdir(exist_ok=True)
    temporary = logs / 'tmp'
    temporary.mkdir(exist_ok=True)
    os.environ.update(TEMP=str(temporary), TMP=str(temporary), TMPDIR=str(temporary),
                      PYTHONUTF8='1', PYTHONDONTWRITEBYTECODE='1', PYTHONUNBUFFERED='1')
    config = json.loads((ROOT / 'desktop.json').read_text(encoding='utf-8'))
    log_path = logs / datetime.now().strftime('run_%Y%m%d_%H%M%S.log')
    with log_path.open('a', encoding='utf-8', buffering=1) as log:
        def message(line):
            print(line, flush=True)
            log.write(line + '\n')
        environment = ROOT / '.venv'
        python = environment / ('Scripts/python.exe' if os.name == 'nt' else 'bin/python')
        if not python.exists():
            message('Python 환경을 준비합니다.')
            venv.create(environment, with_pip=True)
        fingerprint = hashlib.sha256((ROOT / 'pyproject.toml').read_bytes()).hexdigest()
        marker = environment / '.desktop-installed'
        if not marker.exists() or marker.read_text() != fingerprint:
            message('의존성을 설치합니다.')
            with subprocess.Popen([str(python), '-m', 'pip', 'install', '-e', str(ROOT)],
                                  stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                  text=True, encoding='utf-8', errors='replace') as install:
                for line in install.stdout:
                    message(line.rstrip())
                if install.wait():
                    return 1
            marker.write_text(fingerprint)
        command = config['command']
        if not command:
            arguments = [arg for arg in sys.argv[1:] if arg not in ('--no-browser', '--cli')]
            if not arguments and '--cli' not in sys.argv and '--no-browser' not in sys.argv:
                from desktop_ui import run_gui
                return run_gui(python, message)
            spec = (arguments[0] if arguments else
                    input('JSON 화면 명세 경로 (Enter는 샘플) > ').strip().strip('"'))
            spec = spec or 'samples/spec.sample.json'
            template = input('마스터 PPTX 경로 (Enter는 샘플) > ').strip().strip('"')
            if not template:
                template = 'logs/master.pptx'
                subprocess.run([str(python), 'samples/make_master.py', template], check=True)
            output = input('출력 PPTX 경로 (Enter는 out/storyboard.pptx) > ').strip().strip('"')
            output = output or 'out/storyboard.pptx'
            result = subprocess.run([str(python), '-m', 'sbc', 'build', spec, '--template',
                                     template, '-o', output, '--with-flow'],
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    text=True, encoding='utf-8', errors='replace')
            message(result.stdout)
            return result.returncode
        message(config['name'] + ' · Ctrl+C로 종료합니다.')
        process = subprocess.Popen([str(python), *command], stdout=subprocess.PIPE,
                                   stderr=subprocess.STDOUT, text=True,
                                   encoding='utf-8', errors='replace')
        state = logs / ('desktop_' + str(os.getpid()) + '.json')
        opened = False
        try:
            for line in process.stdout:
                message(line.rstrip())
                match = re.search(r'http://127\.0\.0\.1:\d+', line)
                if match and not opened:
                    url = match.group()
                    with urllib.request.urlopen(url, timeout=10) as response:
                        if response.status != 200:
                            raise RuntimeError('시작 응답을 확인할 수 없습니다.')
                    state.write_text(json.dumps({'launcher_pid': os.getpid(),
                        'server_pid': process.pid, 'url': url}), encoding='utf-8')
                    message('실행 주소 ' + url)
                    if '--no-browser' not in sys.argv:
                        webbrowser.open(url)
                    opened = True
            return process.wait()
        except KeyboardInterrupt:
            return 0
        finally:
            if process.poll() is None:
                if os.name == 'nt':
                    subprocess.run(['taskkill', '/PID', str(process.pid), '/T', '/F'],
                                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                else:
                    process.terminate()
                try:
                    process.wait(timeout=10)
                except subprocess.TimeoutExpired:
                    process.kill()
                    process.wait()
            state.unlink(missing_ok=True)
            message('서버를 종료했습니다.')

if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except Exception as error:
        print('실행 오류 · ' + str(error), file=sys.stderr)
        raise SystemExit(1)
