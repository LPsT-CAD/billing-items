# -*- coding: utf-8 -*-
"""自動更新（免登入）：讀版本公告 → 從公開的 GitHub Release 下載 zip → 換掉 exe → 重新打開。"""
import base64
import hashlib
import json
import os
import subprocess
import sys
import tempfile
import threading
import urllib.request
import webbrowser
import zipfile
from pathlib import Path
from tkinter import messagebox

from version import APP_VERSION, ASSET, REPO, UPDATE_INFO_URL, VERSION_TEXT, parse_version

PAGE = f'https://github.com/{REPO}/releases/latest'
FILE = f'{PAGE}/download/{ASSET}'
TITLE = '請款項次統整'


def fetch_info():
    req = urllib.request.Request(UPDATE_INFO_URL, headers={'Cache-Control': 'no-cache'})
    with urllib.request.urlopen(req, timeout=8) as r:
        return json.loads(r.read().decode('utf-8'))


def is_newer(info):
    v = parse_version(info.get('version', ''))
    return bool(v and v > APP_VERSION)


def download(info, progress=lambda done, total: None):
    """→ 新 exe 的路徑。檢查碼不對就丟例外，不會換檔。"""
    folder = Path(tempfile.mkdtemp(prefix='billing_update_'))
    zp, h, done = folder / ASSET, hashlib.sha256(), 0
    with urllib.request.urlopen(FILE, timeout=30) as r, open(zp, 'wb') as f:
        total = int(r.headers.get('Content-Length') or 0)
        while chunk := r.read(262144):
            f.write(chunk)
            h.update(chunk)
            done += len(chunk)
            progress(done, total)
    if h.hexdigest() != info.get('sha256'):
        raise RuntimeError('下載的檔案不完整或不是這一版，請稍後再試')
    with zipfile.ZipFile(zp) as z:
        name = next(n for n in z.namelist() if n.lower().endswith('.exe'))
        new = folder / 'new.exe'
        with z.open(name) as a, open(new, 'wb') as b:
            while chunk := a.read(1 << 20):
                b.write(chunk)
    zp.unlink()
    return new


def install_and_restart(new, target=None):
    """等這個程式關掉 → 新的蓋過舊的 → 打開。呼叫完要馬上關閉程式。"""
    q = lambda p: "'" + str(p).replace("'", "''") + "'"
    target = target or sys.executable
    script = f"""
$ErrorActionPreference = 'SilentlyContinue'
try {{ Wait-Process -Id {os.getpid()} -Timeout 120 }} catch {{}}
$ok = $false
for ($i = 0; $i -lt 60; $i++) {{
    try {{ Copy-Item -LiteralPath {q(new)} -Destination {q(target)} -Force -ErrorAction Stop; $ok = $true; break }}
    catch {{ Start-Sleep -Milliseconds 500 }}
}}
Start-Process -FilePath {q(target)}
if ($ok) {{ Remove-Item -LiteralPath {q(Path(new).parent)} -Recurse -Force }}
"""
    # PyInstaller 的環境變數不清掉，重開的新版會去找舊版已經刪掉的暫存資料夾
    env = {k: v for k, v in os.environ.items() if not k.startswith(('_PYI', '_MEI'))}
    env['PYINSTALLER_RESET_ENVIRONMENT'] = '1'
    subprocess.Popen(['powershell', '-NoProfile', '-EncodedCommand', base64.b64encode(script.encode('utf-16-le')).decode()],
                     creationflags=0x00000200 | 0x08000000, close_fds=True, env=env,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


class UpdateMixin:
    """主視窗混入。需要 self.busy、self.step、self.pages、self.b_update（按鈕）。核對到一半不會跳出來打擾。"""

    def init_updates(self):
        self.up_info, self.up_asked, self.up_busy = None, False, False
        self.after(1500, self.check_updates)

    def check_updates(self, manual=False):
        def work():
            try:
                info, err = fetch_info(), None
            except Exception as e:
                info, err = None, e
            self.after(0, lambda: self.update_checked(info, err, manual))
        threading.Thread(target=work, daemon=True).start()
        if not manual:
            self.after(4 * 60 * 60 * 1000, self.check_updates)

    def update_checked(self, info, err, manual):
        if err:
            if manual:
                messagebox.showwarning(TITLE, '讀不到版本資訊（可能沒有網路，或公司網路擋了 GitHub），請稍後再試。')
            return
        if not is_newer(info):
            if manual:
                messagebox.showinfo(TITLE, f'目前已經是最新版 v{VERSION_TEXT}。')
            return
        self.up_info = info
        self.draw_update()
        if manual or (self.step == 1 and not self.busy and not self.up_asked):
            self.ask_update()

    def update_clicked(self):
        if not self.up_busy:
            self.ask_update() if self.up_info else self.check_updates(True)

    def draw_update(self, text=None):
        if self.b_update.winfo_exists():
            self.b_update.look = 'main' if self.up_info else 'plain'
            self.b_update.config(text=text or (f'更新到 v{self.up_info["version"]}' if self.up_info else '檢查更新'))

    def ask_update(self):
        self.up_asked, info = True, self.up_info
        if self.busy:
            return messagebox.showinfo(TITLE, '還在讀掃描檔，讀完再更新。')
        lost = '\n\n注意：更新會重開程式，現在核對的資料會不見。' if self.pages else ''
        msg = f'有新版 v{info["version"]}（目前 v{VERSION_TEXT}）\n\n{info.get("notes", "")}{lost}\n\n'
        if not getattr(sys, 'frozen', False):
            return messagebox.askyesno(TITLE, msg + '要打開下載頁嗎？') and webbrowser.open(PAGE)
        if not messagebox.askyesno(TITLE, msg + '要現在更新嗎？'):
            return
        self.up_busy = True
        say = lambda d, t: self.after(0, lambda: self.draw_update(f'下載中 {d / t:.0%}' if t else '下載中…'))

        def work():
            last = [-1]

            def progress(d, t):
                if t and d * 100 // t != last[0]:
                    last[0] = d * 100 // t
                    say(d, t)
            try:
                new, err = download(info, progress), None
            except Exception as e:
                new, err = None, e
            self.after(0, lambda: self.update_ready(new, err))
        threading.Thread(target=work, daemon=True).start()

    def update_ready(self, new, err):
        self.up_busy = False
        self.draw_update()
        if not err:
            try:
                probe = Path(sys.executable).with_name('.billing_update_test')
                probe.write_text('x')
                probe.unlink()
            except OSError:
                err = '程式放的資料夾不能寫入，請把程式放到桌面或自己的資料夾'
        if err:
            if messagebox.askyesno(TITLE, f'自動更新沒有成功：{err}\n\n要打開下載頁自己下載嗎？'):
                webbrowser.open(PAGE)
            return
        if messagebox.askokcancel(TITLE, '新版下載好了。按「確定」會關掉程式、換成新版，再自動打開。'):
            install_and_restart(new)
            self.destroy()
