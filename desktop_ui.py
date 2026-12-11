"""Small desktop entry form for the existing screen specification compiler."""

from pathlib import Path
import subprocess
from threading import Thread
import tkinter as tk
from tkinter import filedialog, ttk


class ComposerWindow:
    def __init__(self, window, python, message):
        self.window = window
        self.python = str(python)
        self.message = message
        window.title('화면설계 스토리보드')
        window.geometry('760x360')
        window.minsize(620, 340)
        frame = ttk.Frame(window, padding=24)
        frame.pack(fill='both', expand=True)
        frame.columnconfigure(1, weight=1)
        ttk.Label(frame, text='화면설계 스토리보드', font=('맑은 고딕', 18, 'bold')).grid(
            row=0, column=0, columnspan=3, sticky='w', pady=(0, 10))
        ttk.Label(frame, text='JSON 화면 명세와 PowerPoint 마스터로 편집 가능한 PPTX를 만듭니다.').grid(
            row=1, column=0, columnspan=3, sticky='w', pady=(0, 18))
        self.spec = tk.StringVar(value='samples/spec.sample.json')
        self.template = tk.StringVar()
        self.output = tk.StringVar(value='out/storyboard.pptx')
        for row, (label, variable, extension) in enumerate([
            ('JSON 화면 명세', self.spec, '.json'),
            ('마스터 PPTX', self.template, '.pptx'),
            ('출력 PPTX', self.output, '.pptx'),
        ], start=2):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky='w', padx=(0, 16), pady=7)
            ttk.Entry(frame, textvariable=variable).grid(row=row, column=1, sticky='ew', pady=7)
            ttk.Button(frame, text='찾아보기', command=lambda v=variable, e=extension, save=row == 4:
                       self.choose_file(v, e, save)).grid(row=row, column=2, padx=(10, 0), pady=7)
        ttk.Label(frame, text='마스터를 비워 두면 샘플 마스터를 자동 생성합니다.').grid(
            row=5, column=1, columnspan=2, sticky='w', pady=(0, 10))
        self.status = tk.StringVar(value='입력 경로를 확인하고 생성 버튼을 누르세요.')
        ttk.Label(frame, textvariable=self.status, wraplength=680).grid(
            row=6, column=0, columnspan=3, sticky='w', pady=(8, 12))
        self.build_button = ttk.Button(frame, text='PPTX 생성', command=self.build)
        self.build_button.grid(row=7, column=1, sticky='e')
        ttk.Button(frame, text='닫기', command=window.destroy).grid(row=7, column=2, padx=(10, 0))

    def choose_file(self, variable, extension, save):
        chooser = filedialog.asksaveasfilename if save else filedialog.askopenfilename
        filename = chooser(parent=self.window, filetypes=[(extension, '*' + extension)],
                           defaultextension=extension)
        if filename:
            variable.set(filename)

    def build(self):
        spec = self.spec.get().strip().strip('"') or 'samples/spec.sample.json'
        template = self.template.get().strip().strip('"')
        output = self.output.get().strip().strip('"') or 'out/storyboard.pptx'
        self.build_button.state(['disabled'])
        self.status.set('PPTX를 생성하고 있습니다.')
        Thread(target=self.compile, args=(spec, template, output), daemon=True).start()

    def compile(self, spec, template, output):
        try:
            if not template:
                template = 'logs/master.pptx'
                result = subprocess.run([self.python, 'samples/make_master.py', template],
                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                    encoding='utf-8', errors='replace')
                if result.returncode:
                    raise ValueError(result.stdout.strip())
            result = subprocess.run([self.python, '-m', 'sbc', 'build', spec, '--template', template,
                '-o', output, '--with-flow'], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, encoding='utf-8', errors='replace')
            self.message(result.stdout)
            if result.returncode:
                raise ValueError(result.stdout.strip())
            text = '생성 완료 · ' + str(Path(output).resolve())
        except Exception as error:
            text = '생성 실패 · ' + str(error)
            self.message(text)
        try:
            self.window.after(0, self.finished, text)
        except RuntimeError:
            pass

    def finished(self, text):
        self.status.set(text)
        self.build_button.state(['!disabled'])


def run_gui(python, message):
    window = tk.Tk()
    ComposerWindow(window, python, message)
    window.mainloop()
    return 0
