# -*- coding: utf-8 -*-
"""
PC移行ツール  -  旧PCで「退避」、新PCで「復元」
------------------------------------------------------------
対象OS : Windows 10 / 11
要件   : Python 3.10 以上（標準ライブラリのみ）
配布   : pyinstaller --onefile --noconsole --name PCMigrator pc_migrator.py

退避データの構成:
  PCMigrate_<PC名>_<ユーザー>_<日時>/
    manifest.json        … 復元時に読む目録
    report.txt           … 棚卸しレポート（手動対応チェックリスト付き）
    errors.txt           … コピー失敗など
    backup_log.txt / restore_log_*.txt
    files/UserFolders/…  … デスクトップ・ドキュメント等
    files/Custom/…       … 追加フォルダ
    files/Browser/…      … Chrome/Edge ブックマーク、Firefox バックアップ
    files/Outlook/…      … 署名、PST
    settings/*.json      … プリンタ・ネットワークドライブ・環境変数・アプリ一覧
    settings/wifi/*.xml  … Wi-Fi プロファイル
    settings/certs/*     … 個人証明書（PFX はパスワード保護）
    settings/taskband.reg / files/Taskbar/ … タスクバーのピン留め
    files/StickyNotes/   … 付箋（plum.sqlite）
"""
from __future__ import annotations

import base64
import ctypes
import datetime as dt
import json
import os
import queue
import re
import shutil
import sqlite3
import stat
import subprocess
import sys
import threading
import time
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk
from urllib.request import pathname2url

IS_WIN = os.name == "nt"
if IS_WIN:
    import winreg
    from ctypes import wintypes

APP_NAME = "PC移行ツール"
APP_VER = "1.0.0"
MANIFEST = "manifest.json"
CHUNK = 4 * 1024 * 1024
NO_WINDOW = 0x08000000 if IS_WIN else 0

# ファイル属性
ATTR_REPARSE = 0x400
ATTR_OFFLINE = 0x1000
ATTR_RECALL_ON_OPEN = 0x40000
ATTR_RECALL_ON_DATA = 0x400000
CLOUD_ATTRS = ATTR_OFFLINE | ATTR_RECALL_ON_OPEN | ATTR_RECALL_ON_DATA
# ジャンクション / シンボリックリンク（辿らない）。OneDrive のクラウド reparse は辿る
LINK_TAGS = {0xA0000003, 0xA000000C}

SKIP_FILES = {"thumbs.db"}
VIRTUAL_PORTS = {"PORTPROMPT:", "SHRFAX:", "NUL:", "XPSPORT:"}

# (User Shell Folders の値名, 表示名, 退避フォルダ名 兼 既定フォルダ名)
SHELL_FOLDERS = [
    ("Desktop", "デスクトップ", "Desktop"),
    ("Personal", "ドキュメント", "Documents"),
    ("My Pictures", "ピクチャ", "Pictures"),
    ("My Video", "ビデオ", "Videos"),
    ("My Music", "ミュージック", "Music"),
    ("{374DE290-123F-4565-9164-39C4925E467B}", "ダウンロード", "Downloads"),
    ("Favorites", "お気に入り", "Favorites"),
]

STICKY_DIR = r"%LOCALAPPDATA%\Packages\Microsoft.MicrosoftStickyNotes_8wekyb3d8bbwe\LocalState"
STICKY_EXE = "Microsoft.Notes.exe"
TASKBAR_DIR = r"%APPDATA%\Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar"
TASKBAND_KEY = r"HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband"

CHROMIUM = [
    ("Chrome", r"%LOCALAPPDATA%\Google\Chrome\User Data", "chrome.exe"),
    ("Edge", r"%LOCALAPPDATA%\Microsoft\Edge\User Data", "msedge.exe"),
]

RESTORE_CATS = [
    ("user_folders", "ユーザーフォルダ"),
    ("custom", "追加フォルダ"),
    ("chromium", "Chrome / Edge ブックマーク（既存はバックアップして置換）"),
    ("firefox", "Firefox ブックマーク（デスクトップに展開）"),
    ("outlook_signatures", "Outlook 署名"),
    ("pst", "Outlook PST ファイル"),
    ("printers", "プリンタ（共有プリンタを再接続・既定を設定）"),
    ("netdrives", "ネットワークドライブ"),
    ("wifi", "Wi-Fi プロファイル"),
    ("env", "ユーザー環境変数（既存は上書きせず、Path は追記）"),
    ("sticky", "付箋（既存はバックアップして置換）"),
    ("certs", "個人証明書（PFX をインポート）"),
    ("taskbar", "タスクバーのピン留め（最後にエクスプローラーを再起動）"),
]

POLICIES = [
    ("newer", "新しい場合のみ上書き（推奨）"),
    ("skip", "既存ファイルは上書きしない"),
    ("always", "常に上書き"),
]

CHECKLIST = [
    "ブラウザの保存パスワード・Cookie（暗号化されており移行不可 → ブラウザ同期 or CSV エクスポート）",
    "アプリ本体の再インストールとライセンス認証（アプリ一覧を参照）",
    "ローカル / TCP-IP プリンタのドライバ導入と再作成",
    "Outlook のアカウント設定と PST の再接続（ファイル → 開く/エクスポート → Outlook データファイルを開く）",
    "証明書: 秘密鍵をエクスポートできないもの（TPM 保護・Intune/SCEP 配布など）は再発行",
    "VPN クライアント・資格情報マネージャー",
    "タスクバーのピン留めの表示確認（アプリ未インストールだとアイコンが欠ける）",
    "スタートメニューのピン留め / 既定のアプリ",
    "退避データ（特に Wi-Fi キー・PST）は作業後に削除、または暗号化ドライブで保管",
]

PS_PRINTERS = r"""
$p = @(Get-Printer | Select-Object Name,@{n='Type';e={"$($_.Type)"}},PortName,DriverName,Shared,ShareName,ComputerName)
$ports = @(Get-PrinterPort | Select-Object Name,PrinterHostAddress)
$def = (Get-CimInstance Win32_Printer -Filter "Default=TRUE").Name
[pscustomobject]@{printers=$p; ports=$ports; default=$def} | ConvertTo-Json -Depth 4 -Compress
"""


# ------------------------------------------------------------------ utils
class Cancelled(Exception):
    pass


def now_stamp() -> str:
    return dt.datetime.now().strftime("%Y%m%d_%H%M%S")


def fmt_size(n: float) -> str:
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.0f} {u}" if u == "B" else f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.2f} TB"


def lp(path: str) -> str:
    """260文字超のパス対策（\\\\?\\ プレフィックス）"""
    if not IS_WIN:
        return path
    path = os.path.abspath(path)
    if path.startswith("\\\\?\\"):
        return path
    if path.startswith("\\\\"):
        return "\\\\?\\UNC\\" + path[2:]
    return "\\\\?\\" + path


def norm(p: str) -> str:
    return os.path.normcase(os.path.abspath(p)).rstrip("\\/")


def is_under(child: str, parent: str) -> bool:
    c, p = norm(child), norm(parent)
    return c == p or c.startswith(p + os.sep)


def replace_ci(s: str, old: str, new: str) -> str:
    return re.sub(re.escape(old), lambda _m: new, s, flags=re.IGNORECASE) if old else s


def as_list(x):
    if x is None:
        return []
    return x if isinstance(x, list) else [x]


def dec(b: bytes) -> str:
    if not b:
        return ""
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("cp932", "replace")


def run_cmd(args, timeout=120):
    """args は list か str（netsh のように独自クォートが必要なものは str で渡す）"""
    try:
        cp = subprocess.run(args, stdin=subprocess.DEVNULL, capture_output=True,
                            timeout=timeout, creationflags=NO_WINDOW)
        return cp.returncode, (dec(cp.stdout) + dec(cp.stderr)).strip()
    except Exception as e:  # noqa: BLE001
        return -1, str(e)


def run_ps(script: str, timeout=180):
    pre = ("$ProgressPreference='SilentlyContinue';"
           "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8;")
    enc = base64.b64encode((pre + script).encode("utf-16-le")).decode("ascii")
    try:
        cp = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive",
             "-ExecutionPolicy", "Bypass", "-EncodedCommand", enc],
            stdin=subprocess.DEVNULL, capture_output=True,
            timeout=timeout, creationflags=NO_WINDOW)
        return cp.returncode, dec(cp.stdout).strip(), dec(cp.stderr).strip()
    except Exception as e:  # noqa: BLE001
        return -1, "", str(e)


def ps_quote(s: str) -> str:
    return "'" + s.replace("'", "''") + "'"


def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:  # noqa: BLE001
        return False


def is_running(exe: str) -> bool:
    _, out = run_cmd(["tasklist", "/FI", f"IMAGENAME eq {exe}", "/NH"])
    return exe.lower() in out.lower()


def wjson(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def rjson(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def write_text(path, lines):
    with open(path, "w", encoding="utf-8-sig", newline="\r\n") as f:
        f.write("\n".join(lines) + "\n")


# --------------------------------------------------------------- registry
def reg_values(root, path, view=0) -> dict:
    out = {}
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as k:
            i = 0
            while True:
                try:
                    name, val, typ = winreg.EnumValue(k, i)
                except OSError:
                    break
                out[name] = (val, typ)
                i += 1
    except OSError:
        pass
    return out


def reg_subkeys(root, path, view=0) -> list:
    res = []
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as k:
            i = 0
            while True:
                try:
                    res.append(winreg.EnumKey(k, i))
                except OSError:
                    break
                i += 1
    except OSError:
        pass
    return res


def rv(vals: dict, name: str, default=""):
    return vals.get(name, (default, None))[0]


# -------------------------------------------------------------- discovery
def shell_folder(value_name: str, default_name: str) -> str:
    vals = reg_values(winreg.HKEY_CURRENT_USER,
                      r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
    if value_name in vals:
        return os.path.expandvars(vals[value_name][0])
    return os.path.join(os.environ.get("USERPROFILE", ""), default_name)


def is_onedrive(path: str) -> bool:
    for k in ("OneDrive", "OneDriveCommercial", "OneDriveConsumer"):
        r = os.environ.get(k)
        if r and is_under(path, r):
            return True
    return "onedrive" in path.lower()


def system_info() -> dict:
    cv = reg_values(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion")
    build = str(rv(cv, "CurrentBuildNumber"))
    prod = str(rv(cv, "ProductName"))
    if build.isdigit() and int(build) >= 22000:
        prod = prod.replace("Windows 10", "Windows 11")
    return {
        "computer": os.environ.get("COMPUTERNAME", ""),
        "user": os.environ.get("USERNAME", ""),
        "domain": os.environ.get("USERDOMAIN", ""),
        "profile": os.environ.get("USERPROFILE", ""),
        "os": f"{prod} {rv(cv, 'DisplayVersion')} (build {build})",
    }


def chromium_profiles(user_data: str):
    res = []
    if os.path.isdir(user_data):
        for name in sorted(os.listdir(user_data)):
            if name == "Default" or name.startswith("Profile "):
                bm = os.path.join(user_data, name, "Bookmarks")
                if os.path.isfile(bm):
                    res.append((name, bm))
    return res


def firefox_profiles():
    base = os.path.expandvars(r"%APPDATA%\Mozilla\Firefox\Profiles")
    res = []
    if os.path.isdir(base):
        for name in sorted(os.listdir(base)):
            bb = os.path.join(base, name, "bookmarkbackups")
            if os.path.isdir(bb) and os.listdir(bb):
                res.append((name, bb))
    return res


def find_psts():
    dirs = [os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Outlook"),
            os.path.join(shell_folder("Personal", "Documents"), "Outlook Files")]
    res = []
    for d in dirs:
        if os.path.isdir(d):
            for name in os.listdir(d):
                p = os.path.join(d, name)
                if name.lower().endswith(".pst") and os.path.isfile(p):
                    res.append(p)
    return res


def network_drives():
    res = []
    for letter in reg_subkeys(winreg.HKEY_CURRENT_USER, "Network"):
        v = reg_values(winreg.HKEY_CURRENT_USER, "Network\\" + letter)
        if rv(v, "RemotePath"):
            res.append({"letter": letter.upper(), "path": rv(v, "RemotePath"),
                        "user": rv(v, "UserName")})
    return res


def user_env():
    vals = reg_values(winreg.HKEY_CURRENT_USER, "Environment")
    return [{"name": n, "value": v, "type": t} for n, (v, t) in vals.items()
            if t in (winreg.REG_SZ, winreg.REG_EXPAND_SZ)]


def installed_apps():
    key = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
    seen = {}
    for root, view in ((winreg.HKEY_LOCAL_MACHINE, winreg.KEY_WOW64_64KEY),
                       (winreg.HKEY_LOCAL_MACHINE, winreg.KEY_WOW64_32KEY),
                       (winreg.HKEY_CURRENT_USER, 0)):
        for sub in reg_subkeys(root, key, view):
            v = reg_values(root, key + "\\" + sub, view)
            name = str(rv(v, "DisplayName")).strip()
            if not name or rv(v, "SystemComponent", 0) == 1 or "ParentKeyName" in v:
                continue
            seen.setdefault(name.lower(), {
                "name": name,
                "version": str(rv(v, "DisplayVersion")),
                "publisher": str(rv(v, "Publisher")),
            })
    return sorted(seen.values(), key=lambda a: a["name"].lower())


def broadcast_env_change():
    try:
        f = ctypes.windll.user32.SendMessageTimeoutW
        f.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPCWSTR,
                      wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t)]
        res = ctypes.c_size_t()
        f(0xFFFF, 0x001A, 0, "Environment", 0x0002, 5000, ctypes.byref(res))
    except Exception:  # noqa: BLE001
        pass


# ------------------------------------------------- 付箋 / タスクバー / 証明書
def backup_sticky(out_dir, rep) -> int | None:
    """付箋 DB を SQLite のバックアップ API で整合性のあるスナップショットとして保存。
    戻り値: 付箋の件数（不明なら -1）、データなしなら None"""
    ls = os.path.expandvars(STICKY_DIR)
    src = os.path.join(ls, "plum.sqlite")
    if not os.path.isfile(src):
        rep.log("付箋: データなし")
        return None
    os.makedirs(out_dir, exist_ok=True)
    dst = os.path.join(out_dir, "plum.sqlite")
    try:
        s = sqlite3.connect("file:" + pathname2url(src) + "?mode=ro", uri=True)
        d = sqlite3.connect(dst)
        with d:
            s.backup(d)
        s.close()
        d.close()
        method = "SQLite スナップショット"
    except sqlite3.Error as e:
        rep.log(f"付箋: スナップショット失敗（{e}）→ ファイルコピーで退避")
        if os.path.exists(dst):
            os.remove(dst)
        for suf in ("", "-wal", "-shm"):
            if os.path.exists(src + suf):
                shutil.copy2(src + suf, dst + suf)
        method = "ファイルコピー"
    count = -1
    try:
        c = sqlite3.connect("file:" + pathname2url(dst) + "?mode=ro", uri=True)
        count = c.execute("SELECT COUNT(*) FROM Note").fetchone()[0]
        c.close()
    except sqlite3.Error:
        pass
    rep.log(f"付箋: 退避完了（{method}、{count if count >= 0 else '?'} 件）")
    return count


def restore_sticky(src_dir, rep):
    ls = os.path.expandvars(STICKY_DIR)
    if not os.path.isdir(ls):
        rep.log("【要対応】付箋アプリを一度起動して閉じてから、付箋だけ再度復元してください")
        return
    if is_running(STICKY_EXE):
        rep.log("⚠ 付箋アプリが起動中のためスキップ（終了して再実行してください）")
        return
    ts = now_stamp()
    for suf in ("", "-wal", "-shm"):
        cur = os.path.join(ls, "plum.sqlite" + suf)
        if os.path.exists(cur):
            os.replace(cur, f"{cur}.pcm_bak_{ts}")
    for suf in ("", "-wal", "-shm"):
        s = os.path.join(src_dir, "plum.sqlite" + suf)
        if os.path.exists(s):
            shutil.copy2(s, os.path.join(ls, "plum.sqlite" + suf))
    rep.log(f"付箋: 復元完了（既存は plum.sqlite*.pcm_bak_{ts} として保存）")


def start_explorer():
    if is_admin():  # 昇格したままシェルを起動しないよう、権限を落として起動
        rc, _ = run_cmd(["runas", "/trustlevel:0x20000", "explorer.exe"])
        if rc == 0:
            return
    subprocess.Popen(["explorer.exe"])


def restore_taskbar(lnk_src, reg_file, rep):
    rep.status("タスクバーのピン留めを復元中（エクスプローラーを再起動します）…")
    dst = os.path.expandvars(TASKBAR_DIR)
    run_cmd(["taskkill", "/f", "/im", "explorer.exe"])
    time.sleep(1.5)
    try:
        n = 0
        if lnk_src and os.path.isdir(lnk_src):
            os.makedirs(dst, exist_ok=True)
            for f in os.listdir(lnk_src):
                if f.lower().endswith(".lnk"):
                    shutil.copy2(os.path.join(lnk_src, f), os.path.join(dst, f))
                    n += 1
        rep.log(f"タスクバー: ショートカット {n} 件をコピー")
        if reg_file and os.path.isfile(reg_file):
            rc, out = run_cmd(["reg", "import", reg_file])
            rep.log("タスクバー: 配置情報をインポート" if rc == 0 else f"⚠ タスクバー配置のインポート失敗: {out[:200]}")
    finally:
        start_explorer()
    rep.log("※ 未インストールのアプリや Store アプリのピンは表示されないことがあります")


def export_certs(out_dir, pw, rep) -> list:
    os.makedirs(out_dir, exist_ok=True)
    script = (f"$pw=ConvertTo-SecureString {ps_quote(pw)} -AsPlainText -Force;"
              f"$dir={ps_quote(out_dir)};" + r"""
$res=@()
foreach($c in Get-ChildItem Cert:\CurrentUser\My){
  $o=[ordered]@{thumb=$c.Thumbprint;subject=$c.Subject;issuer=$c.Issuer;
    notafter=$c.NotAfter.ToString('yyyy-MM-dd');haskey=$c.HasPrivateKey;file='';result=''}
  if($c.HasPrivateKey){
    try{ Export-PfxCertificate -Cert $c -FilePath (Join-Path $dir ($c.Thumbprint+'.pfx')) -Password $pw -ErrorAction Stop | Out-Null
         $o.file=$c.Thumbprint+'.pfx'; $o.result='pfx' }
    catch{ $o.result='key-not-exportable' }
  }
  if(-not $o.file){
    try{ Export-Certificate -Cert $c -FilePath (Join-Path $dir ($c.Thumbprint+'.cer')) -ErrorAction Stop | Out-Null
         $o.file=$c.Thumbprint+'.cer'; if(-not $o.result){$o.result='cer'} }
    catch{ $o.result='failed' }
  }
  $res+=[pscustomobject]$o
}
ConvertTo-Json -InputObject @($res) -Depth 3 -Compress
""")
    rc, out, err = run_ps(script, timeout=300)
    try:
        lst = as_list(json.loads(out)) if out else []
    except ValueError:
        rep.log(f"⚠ 証明書のエクスポートに失敗: {err[:200]}")
        return []
    pfx = sum(1 for c in lst if c["result"] == "pfx")
    ng = sum(1 for c in lst if c["result"] == "key-not-exportable")
    rep.log(f"証明書: {len(lst)} 件（PFX {pfx} / 秘密鍵エクスポート不可 {ng}）")
    return lst


def import_certs(src_dir, lst, pw, rep):
    rep.status("証明書をインポート中…")
    for c in lst:
        name = c.get("subject") or c.get("thumb")
        if c.get("result") == "key-not-exportable":
            rep.log(f"【要対応】秘密鍵がエクスポート不可のため再発行が必要: {name}")
            continue
        if not str(c.get("file", "")).endswith(".pfx"):
            continue  # 秘密鍵なしの証明書は参照用に保存のみ
        path = os.path.join(src_dir, c["file"])
        script = (f"$t={ps_quote(c['thumb'])};"
                  r"if(Test-Path ('Cert:\CurrentUser\My\' + $t)){'EXISTS'}else{"
                  f"$pw=ConvertTo-SecureString {ps_quote(pw)} -AsPlainText -Force;"
                  f"Import-PfxCertificate -FilePath {ps_quote(path)} "
                  r"-CertStoreLocation Cert:\CurrentUser\My -Password $pw -Exportable -ErrorAction Stop | Out-Null;'OK'}")
        rc, out, err = run_ps(script)
        if out.strip() == "EXISTS":
            rep.log(f"証明書: 既に存在  {name}")
        elif out.strip() == "OK":
            rep.log(f"証明書インポート: {name}（期限 {c.get('notafter')}）")
        else:
            rep.log(f"⚠ 証明書インポート失敗: {name}  {err.splitlines()[0][:150] if err else ''}")


# ----------------------------------------------------------------- engine
class Reporter:
    def __init__(self, q: queue.Queue):
        self.q = q
        self.lines: list[str] = []

    def log(self, msg: str):
        line = f"{dt.datetime.now():%H:%M:%S}  {msg}"
        self.lines.append(line)
        self.q.put(("log", line))

    def status(self, s: str):
        self.q.put(("status", s))

    def progress(self, done: int, total: int):
        self.q.put(("prog", done, total))


class Copier:
    def __init__(self, rep: Reporter, cancel: threading.Event, skip_cloud=False):
        self.rep, self.cancel, self.skip_cloud = rep, cancel, skip_cloud
        self.total = self.done = 0
        self.files = self.skipped = self.cloud = 0
        self.errors: list[str] = []
        self._t = 0.0

    def check(self):
        if self.cancel.is_set():
            raise Cancelled()

    def tick(self, force=False):
        t = time.monotonic()
        if force or t - self._t > 0.2:
            self._t = t
            self.rep.progress(self.done, self.total)

    def walk(self, root, record_errors):
        stack = [root]
        while stack:
            self.check()
            d = stack.pop()
            try:
                with os.scandir(lp(d)) as it:
                    entries = list(it)
            except OSError as e:
                if record_errors:
                    self.errors.append(f"[読込不可] {d}: {e.strerror or e}")
                continue
            for e in entries:
                full = os.path.join(d, e.name)
                try:
                    st = e.stat(follow_symlinks=False)
                except OSError as ex:
                    if record_errors:
                        self.errors.append(f"[属性取得不可] {full}: {ex.strerror or ex}")
                    continue
                attrs = getattr(st, "st_file_attributes", 0)
                if attrs & ATTR_REPARSE and getattr(st, "st_reparse_tag", 0) in LINK_TAGS:
                    continue  # 「My Music」等のジャンクションは辿らない
                if stat.S_ISDIR(st.st_mode):
                    stack.append(full)
                elif stat.S_ISREG(st.st_mode) and e.name.lower() not in SKIP_FILES:
                    yield full, st, bool(attrs & CLOUD_ATTRS)

    def measure(self, src, kind) -> int:
        if kind == "file":
            try:
                return os.stat(lp(src)).st_size
            except OSError:
                return 0
        total = 0
        for _, st, cloud in self.walk(src, True):
            if cloud and self.skip_cloud:
                self.cloud += 1
                continue
            total += st.st_size
        return total

    @staticmethod
    def need_copy(st, dst, policy) -> bool:
        try:
            d = os.stat(lp(dst))
        except OSError:
            return True
        if policy == "always":
            return True
        if d.st_size == st.st_size and abs(d.st_mtime - st.st_mtime) <= 2:
            return False
        if policy == "skip":
            return False
        return st.st_mtime > d.st_mtime + 2  # newer

    def copy_file(self, src, dst, st=None, policy="always") -> bool:
        self.check()
        try:
            if st is None:
                st = os.stat(lp(src))
            if not self.need_copy(st, dst, policy):
                self.skipped += 1
                self.done += st.st_size
                self.tick()
                return False
            os.makedirs(lp(os.path.dirname(dst)), exist_ok=True)
            tmp = dst + ".pcm_part"
            try:
                with open(lp(src), "rb") as fs, open(lp(tmp), "wb") as fd:
                    while True:
                        self.check()
                        buf = fs.read(CHUNK)
                        if not buf:
                            break
                        fd.write(buf)
                        self.done += len(buf)
                        self.tick()
                shutil.copystat(lp(src), lp(tmp))
                if os.path.exists(lp(dst)):
                    os.chmod(lp(dst), stat.S_IWRITE)
                os.replace(lp(tmp), lp(dst))
            except BaseException:
                try:
                    os.remove(lp(tmp))
                except OSError:
                    pass
                raise
            self.files += 1
            return True
        except Cancelled:
            raise
        except OSError as e:
            self.errors.append(f"[コピー失敗] {src}: {e.strerror or e}")
            return False

    def copy_tree(self, src, dst, policy="always"):
        n = b = 0
        for full, st, cloud in self.walk(src, False):
            if cloud and self.skip_cloud:
                continue
            if self.copy_file(full, os.path.join(dst, os.path.relpath(full, src)), st, policy):
                n += 1
                b += st.st_size
        return n, b


# ----------------------------------------------------------------- backup
def do_backup(opt, rep: Reporter, cancel: threading.Event) -> str:
    info = system_info()
    dest = opt["dest"]
    man = {"tool": APP_NAME, "version": APP_VER,
           "created": dt.datetime.now().isoformat(timespec="seconds"), **info, "items": {}}
    it = man["items"]
    jobs = []  # (label, src, rel, kind)

    rep.status("退避対象を確認中…")
    if opt["folders"]:
        uf = it["user_folders"] = {}
        for key, label, en in SHELL_FOLDERS:
            if key not in opt["folders"]:
                continue
            src = shell_folder(key, en)
            if not os.path.isdir(src):
                rep.log(f"スキップ（フォルダなし）: {label}  {src}")
                continue
            if opt["skip_onedrive"] and is_onedrive(src):
                rep.log(f"スキップ（OneDrive 同期）: {label}  {src}")
                uf[key] = {"label": label, "source": src, "skipped": "OneDrive 同期"}
                continue
            rel = f"files/UserFolders/{en}"
            uf[key] = {"label": label, "source": src, "rel": rel, "folder": en}
            jobs.append((label, src, rel, "dir"))

    for i, src in enumerate(opt["custom"], 1):
        if not os.path.isdir(src):
            rep.log(f"スキップ（フォルダなし）: {src}")
            continue
        base = os.path.basename(src.rstrip("\\/")) or f"Drive_{src[0]}"
        rel = f"files/Custom/{i:02d}_{base}"
        it.setdefault("custom", []).append({"source": src, "rel": rel})
        jobs.append((f"追加: {src}", src, rel, "dir"))

    if opt["chromium"]:
        for bname, ud, _exe in CHROMIUM:
            for prof, bm in chromium_profiles(os.path.expandvars(ud)):
                rel = f"files/Browser/{bname}/{prof}/Bookmarks"
                it.setdefault("chromium", []).append({"browser": bname, "profile": prof, "rel": rel})
                jobs.append((f"{bname} ブックマーク ({prof})", bm, rel, "file"))

    if opt["firefox"]:
        for prof, bb in firefox_profiles():
            rel = f"files/Browser/Firefox/{prof}"
            it.setdefault("firefox", []).append({"profile": prof, "rel": rel})
            jobs.append((f"Firefox ブックマーク ({prof})", bb, rel, "dir"))

    if opt["sig"]:
        sig = os.path.expandvars(r"%APPDATA%\Microsoft\Signatures")
        if os.path.isdir(sig):
            it["outlook_signatures"] = {"rel": "files/Outlook/Signatures"}
            jobs.append(("Outlook 署名", sig, "files/Outlook/Signatures", "dir"))

    if opt["pst"]:
        docs = shell_folder("Personal", "Documents")
        docs_in = "rel" in it.get("user_folders", {}).get("Personal", {})
        psts = find_psts()
        if psts and is_running("outlook.exe"):
            rep.log("⚠ Outlook が起動中です。PST はロックされてコピーできない可能性があります。")
        for i, p in enumerate(psts, 1):
            ent = {"source": p}
            if docs_in and is_under(p, docs):
                ent["note"] = "ドキュメントに含めて退避"
            else:
                ent["rel"] = f"files/Outlook/PST/{i:02d}_{os.path.basename(p)}"
                jobs.append((f"PST {os.path.basename(p)}", p, ent["rel"], "file"))
            it.setdefault("pst", []).append(ent)

    if opt["taskbar"]:
        tb = os.path.expandvars(TASKBAR_DIR)
        it["taskbar"] = {}
        if os.path.isdir(tb):
            it["taskbar"]["lnk"] = "files/Taskbar/TaskBar"
            jobs.append(("タスクバーのピン留め", tb, "files/Taskbar/TaskBar", "dir"))

    for label, src, _rel, kind in jobs:
        if kind == "dir" and is_under(dest, src):
            raise RuntimeError(f"保存先が退避対象「{label}」の中にあります。外付けドライブ等を指定してください。")

    # --- サイズ計算と空き容量チェック ---
    cp = Copier(rep, cancel, skip_cloud=True)
    rep.status("サイズを計算中…")
    sizes = []
    for label, src, _rel, kind in jobs:
        s = cp.measure(src, kind)
        sizes.append(s)
        rep.log(f"対象: {label}  {fmt_size(s)}")
    cp.total = sum(sizes)
    free = shutil.disk_usage(dest).free
    if cp.total > free - 256 * 1024 * 1024:
        raise RuntimeError(f"保存先の空き容量が不足しています（必要 {fmt_size(cp.total)} / 空き {fmt_size(free)}）")
    rep.log(f"合計 {fmt_size(cp.total)}（空き {fmt_size(free)}）")

    root = os.path.join(dest, f"PCMigrate_{info['computer']}_{info['user']}_{now_stamp()}")
    os.makedirs(root)
    P = lambda rel: os.path.join(root, *rel.split("/"))  # noqa: E731
    rep.log(f"保存先: {root}")
    sdata, stats, completed = {}, [], False

    def save(key, rel, obj):
        wjson(P(rel), obj)
        it[key] = rel
        sdata[key] = obj

    try:
        # --- 設定類 ---
        if opt["printers"]:
            rep.status("プリンタ情報を取得中…")
            rc, out, err = run_ps(PS_PRINTERS)
            try:
                data = json.loads(out)
                data["printers"] = as_list(data.get("printers"))
                data["ports"] = as_list(data.get("ports"))
                save("printers", "settings/printers.json", data)
                rep.log(f"プリンタ: {len(data['printers'])} 台")
            except (ValueError, AttributeError):
                rep.log(f"⚠ プリンタ情報の取得に失敗: {err[:300]}")

        if opt["netdrives"]:
            nd = network_drives()
            save("netdrives", "settings/network_drives.json", nd)
            rep.log(f"ネットワークドライブ: {len(nd)} 件")

        if opt["wifi"]:
            rep.status("Wi-Fi プロファイルを書き出し中…")
            d = P("settings/wifi")
            os.makedirs(d, exist_ok=True)
            key = " key=clear" if opt["wifi_key"] else ""
            if opt["wifi_key"] and not is_admin():
                rep.log("⚠ 管理者でないため Wi-Fi パスワードは含まれない可能性があります")
            rc, out = run_cmd(f'netsh wlan export profile folder="{d}"{key}')
            xmls = sorted(f for f in os.listdir(d) if f.lower().endswith(".xml"))
            if xmls:
                it["wifi"] = {"rel": "settings/wifi", "profiles": xmls, "key_clear": opt["wifi_key"]}
                rep.log(f"Wi-Fi プロファイル: {len(xmls)} 件")
            else:
                rep.log(f"Wi-Fi プロファイルなし / 取得失敗: {out[:200]}")

        if opt["env"]:
            ev = user_env()
            save("env", "settings/env.json", ev)
            rep.log(f"ユーザー環境変数: {len(ev)} 件")

        if opt["apps"]:
            apps = installed_apps()
            save("apps", "settings/apps.json", apps)
            rep.log(f"インストール済みアプリ: {len(apps)} 件")

        if opt["sticky"]:
            if is_running(STICKY_EXE):
                rep.log("※ 付箋アプリが起動中です（スナップショットで退避します）")
            cnt = backup_sticky(P("files/StickyNotes"), rep)
            if cnt is not None:
                it["sticky"] = {"rel": "files/StickyNotes", "count": cnt}

        if opt["taskbar"]:
            rc, out = run_cmd(["reg", "export", TASKBAND_KEY, P("settings/taskband.reg"), "/y"])
            if rc == 0:
                it["taskbar"]["reg"] = "settings/taskband.reg"
            else:
                rep.log(f"⚠ タスクバー配置の書き出し失敗: {out[:200]}")
            if not it["taskbar"]:
                del it["taskbar"]

        if opt["certs"]:
            rep.status("証明書をエクスポート中…")
            lst = export_certs(P("settings/certs"), opt["cert_pw"], rep)
            if lst:
                it["certs"] = {"rel": "settings/certs", "list": lst}

        # --- ファイルコピー ---
        for (label, src, rel, kind), size in zip(jobs, sizes):
            rep.status(f"コピー中: {label}")
            if kind == "dir":
                n, b = cp.copy_tree(src, P(rel))
            else:
                ok = cp.copy_file(src, P(rel))
                n, b = (1, size) if ok else (0, 0)
            stats.append((label, n, b))
            rep.log(f"完了: {label}  {n:,} ファイル / {fmt_size(b)}")
        cp.tick(force=True)
        completed = True
    finally:
        if not completed:
            man["incomplete"] = True
        try:
            wjson(P(MANIFEST), man)
            write_backup_report(P("report.txt"), man, stats, cp, sdata)
            if cp.errors:
                write_text(P("errors.txt"), cp.errors)
            write_text(P("backup_log.txt"), rep.lines)
        except OSError as e:
            rep.log(f"⚠ レポート書き込み失敗: {e}")

    return (f"退避が完了しました。\n\n{cp.files:,} ファイル / {fmt_size(cp.done)}\n"
            f"エラー: {len(cp.errors)} 件\n\n保存先:\n{root}")


def write_backup_report(path, man, stats, cp: Copier, sdata):
    it = man["items"]
    L = []
    a = L.append
    a(f"{APP_NAME} 退避レポート (v{APP_VER})")
    a("=" * 64)
    if man.get("incomplete"):
        a("⚠ このバックアップは途中で中止されたため不完全です")
    for k, lab in (("created", "作成日時"), ("computer", "PC名"), ("domain", "ドメイン"),
                   ("user", "ユーザー"), ("os", "OS"), ("profile", "プロファイル")):
        a(f"{lab}: {man.get(k, '')}")

    a("")
    a("■ ファイル")
    for label, n, b in stats:
        a(f"  {label}: {n:,} ファイル / {fmt_size(b)}")
    for e in it.get("user_folders", {}).values():
        if e.get("skipped"):
            a(f"  {e['label']}: 除外（{e['skipped']}）  {e['source']}")
    if cp.cloud:
        a(f"  ※ クラウドのみ（未ダウンロード）のファイル {cp.cloud:,} 件は除外")

    if it.get("pst"):
        a("")
        a("■ Outlook PST（新PCの Outlook で再接続が必要）")
        for e in it["pst"]:
            a(f"  {e['source']}" + (f"  ※{e['note']}" if e.get("note") else ""))

    pr = sdata.get("printers")
    if pr:
        ports = {p.get("Name"): p.get("PrinterHostAddress") or "" for p in pr["ports"]}
        a("")
        a("■ プリンタ")
        for p in pr["printers"]:
            mark = "  ★既定" if p.get("Name") == pr.get("default") else ""
            ip = ports.get(p.get("PortName"), "")
            a(f"  {p.get('Name')}{mark}")
            a(f"      種別:{p.get('Type')}  ドライバ:{p.get('DriverName')}  "
              f"ポート:{p.get('PortName')}" + (f" ({ip})" if ip else ""))

    if "netdrives" in sdata:
        a("")
        a("■ ネットワークドライブ")
        for d in sdata["netdrives"] or [{"letter": "-", "path": "(なし)"}]:
            a(f"  {d['letter']}:  {d['path']}")

    if it.get("wifi"):
        a("")
        a(f"■ Wi-Fi プロファイル（パスワード{'含む' if it['wifi']['key_clear'] else 'なし'}）")
        for f in it["wifi"]["profiles"]:
            a(f"  {f}")

    if "env" in sdata:
        a("")
        a("■ ユーザー環境変数")
        for e in sdata["env"]:
            a(f"  {e['name']} = {e['value']}")

    if "apps" in sdata:
        a("")
        a(f"■ インストール済みアプリ（{len(sdata['apps'])} 件）")
        for x in sdata["apps"]:
            a(f"  {x['name']}  {x['version']}  [{x['publisher']}]")

    if it.get("sticky"):
        a("")
        cnt = it["sticky"]["count"]
        a(f"■ 付箋: {cnt if cnt >= 0 else '?'} 件")

    if it.get("taskbar"):
        a("")
        a("■ タスクバーのピン留め")
        lnk = os.path.join(os.path.dirname(path), *it["taskbar"].get("lnk", "x").split("/"))
        if os.path.isdir(lnk):
            for f in sorted(os.listdir(lnk)):
                a(f"  {os.path.splitext(f)[0]}")

    if it.get("certs"):
        a("")
        a("■ 個人証明書（CurrentUser\\My）")
        lab = {"pfx": "PFX（秘密鍵付き）", "cer": "CER（秘密鍵なし）",
               "key-not-exportable": "⚠ 秘密鍵エクスポート不可 → 再発行", "failed": "⚠ 失敗"}
        for c in it["certs"]["list"]:
            a(f"  {c['subject']}")
            a(f"      発行者:{c['issuer']}  期限:{c['notafter']}  {lab.get(c['result'], c['result'])}")

    a("")
    a("■ 手動対応チェックリスト")
    for line in CHECKLIST:
        a(f"  □ {line}")

    if cp.errors:
        a("")
        a(f"■ エラー {len(cp.errors)} 件（全件は errors.txt）")
        for e in cp.errors[:30]:
            a(f"  {e}")
    write_text(path, L)


# ---------------------------------------------------------------- restore
def do_restore(opt, rep: Reporter, cancel: threading.Event) -> str:
    root, man, sel, pol = opt["src"], opt["manifest"], opt["cats"], opt["policy"]
    it = man.get("items", {})
    P = lambda rel: os.path.join(root, *rel.split("/"))  # noqa: E731
    old_prof = man.get("profile", "")
    new_prof = os.environ.get("USERPROFILE", "")
    fallback = os.path.join(shell_folder("Desktop", "Desktop"), f"移行データ_{man.get('computer', '')}")

    def remap(p):
        if old_prof and is_under(p, old_prof):
            return new_prof + p[len(old_prof):]
        return p

    def drive_ok(p):
        d = os.path.splitdrive(p)[0]
        return bool(d) and os.path.exists(d + "\\")

    jobs = []  # (label, src, dst, kind, policy)
    notes = []

    if "user_folders" in sel:
        for key, e in it.get("user_folders", {}).items():
            if "rel" in e:
                jobs.append((e["label"], P(e["rel"]), shell_folder(key, e["folder"]), "dir", pol))

    if "custom" in sel:
        for e in it.get("custom", []):
            dst = remap(e["source"])
            if not drive_ok(dst):
                dst = os.path.join(fallback, os.path.basename(e["rel"]))
                rep.log(f"元のドライブがないため退避先を変更: {e['source']} → {dst}")
            jobs.append((f"追加: {e['source']}", P(e["rel"]), dst, "dir", pol))

    if "chromium" in sel:
        for e in it.get("chromium", []):
            b = next((c for c in CHROMIUM if c[0] == e["browser"]), None)
            if not b:
                continue
            if is_running(b[2]):
                rep.log(f"⚠ {b[0]} が起動中のためブックマーク復元をスキップ（終了して再実行してください）")
                continue
            dst = os.path.join(os.path.expandvars(b[1]), e["profile"], "Bookmarks")
            if os.path.exists(dst):
                bak = f"{dst}.pcm_bak_{now_stamp()}"
                shutil.copy2(dst, bak)
                rep.log(f"既存ブックマークを退避: {bak}")
            jobs.append((f"{b[0]} ブックマーク ({e['profile']})", P(e["rel"]), dst, "file", "always"))

    if "firefox" in sel:
        for e in it.get("firefox", []):
            dst = os.path.join(fallback, "Firefox", e["profile"])
            jobs.append((f"Firefox ブックマーク ({e['profile']})", P(e["rel"]), dst, "dir", pol))
        if it.get("firefox"):
            notes.append("Firefox: ブックマーク → ブックマークを管理 → インポートとバックアップ → 復元 → "
                         f"ファイルを選択 で {fallback}\\Firefox 内の .jsonlz4 を指定")

    if "outlook_signatures" in sel and it.get("outlook_signatures"):
        jobs.append(("Outlook 署名", P(it["outlook_signatures"]["rel"]),
                     os.path.expandvars(r"%APPDATA%\Microsoft\Signatures"), "dir", pol))

    if "pst" in sel:
        for e in it.get("pst", []):
            if "rel" not in e:
                continue
            dst = remap(e["source"])
            if not drive_ok(dst):
                dst = os.path.join(fallback, "PST", os.path.basename(e["source"]))
            jobs.append((f"PST {os.path.basename(dst)}", P(e["rel"]), dst, "file", pol))
            notes.append(f"Outlook: 「Outlook データファイルを開く」で接続 → {dst}")
        for e in it.get("pst", []):
            if "rel" not in e and "user_folders" in sel:
                notes.append(f"Outlook: 「Outlook データファイルを開く」で接続 → {remap(e['source'])}")
        if any("rel" in e for e in it.get("pst", [])) and is_running("outlook.exe"):
            rep.log("⚠ Outlook が起動中です。PST が上書きできない場合は終了して再実行してください。")

    cp = Copier(rep, cancel)
    completed = False
    try:
        rep.status("サイズを計算中…")
        sizes = [cp.measure(src, kind) for _l, src, _d, kind, _p in jobs]
        cp.total = sum(sizes)
        if jobs:
            free = shutil.disk_usage(new_prof or "C:\\").free
            rep.log(f"復元対象 合計 {fmt_size(cp.total)}（空き {fmt_size(free)}）")
            if cp.total > free - 1024 ** 3:
                raise RuntimeError(f"空き容量が不足しています（必要 {fmt_size(cp.total)} / 空き {fmt_size(free)}）")

        for label, src, dst, kind, policy in jobs:
            rep.status(f"復元中: {label}")
            if kind == "dir":
                n, b = cp.copy_tree(src, dst, policy)
                rep.log(f"完了: {label}  {n:,} ファイル / {fmt_size(b)}  → {dst}")
            else:
                ok = cp.copy_file(src, dst, policy=policy)
                rep.log(f"{'完了' if ok else 'スキップ'}: {label}  → {dst}")
        cp.tick(force=True)

        if "printers" in sel and it.get("printers"):
            restore_printers(rjson(P(it["printers"])), rep)
        if "netdrives" in sel and it.get("netdrives"):
            restore_netdrives(rjson(P(it["netdrives"])), rep)
        if "wifi" in sel and it.get("wifi"):
            rep.status("Wi-Fi プロファイルを追加中…")
            d = P(it["wifi"]["rel"])
            for f in sorted(os.listdir(d)):
                if f.lower().endswith(".xml"):
                    cp.check()
                    rc, out = run_cmd(f'netsh wlan add profile filename="{os.path.join(d, f)}" user=current')
                    rep.log(f"Wi-Fi 追加: {f}" if rc == 0 else f"⚠ Wi-Fi 追加失敗: {f}  {out[:200]}")
        if "env" in sel and it.get("env"):
            restore_env(rjson(P(it["env"])), old_prof, new_prof, rep)
        if "sticky" in sel and it.get("sticky"):
            restore_sticky(P(it["sticky"]["rel"]), rep)
        if "certs" in sel and it.get("certs"):
            import_certs(P(it["certs"]["rel"]), it["certs"]["list"], opt.get("cert_pw", ""), rep)
        if "taskbar" in sel and it.get("taskbar"):
            tb = it["taskbar"]
            restore_taskbar(P(tb["lnk"]) if tb.get("lnk") else None,
                            P(tb["reg"]) if tb.get("reg") else None, rep)
        completed = True
    finally:
        rep.log("-" * 40)
        rep.log(f"コピー {cp.files:,} / スキップ {cp.skipped:,} / エラー {len(cp.errors)}"
                + ("" if completed else "  （中断）"))
        for e in cp.errors[:50]:
            rep.log(e)
        for n in notes:
            rep.log("【要対応】" + n)
        try:
            write_text(os.path.join(root, f"restore_log_{now_stamp()}.txt"), rep.lines + cp.errors[50:])
        except OSError:
            pass

    return (f"復元が完了しました。\n\nコピー {cp.files:,} / スキップ {cp.skipped:,} / "
            f"エラー {len(cp.errors)}\n\n手動対応はログと report.txt を確認してください。")


def restore_printers(data, rep: Reporter):
    rep.status("プリンタを再接続中…")
    _rc, out, _err = run_ps("Get-Printer | Select-Object -ExpandProperty Name | ConvertTo-Json -Compress")
    try:
        existing = {str(n).lower() for n in as_list(json.loads(out))} if out else set()
    except ValueError:
        existing = set()
    for p in as_list(data.get("printers")):
        name = str(p.get("Name", ""))
        if name.lower() in existing:
            rep.log(f"プリンタ: 既に存在  {name}")
            continue
        if p.get("Type") == "Connection" or name.startswith("\\\\"):
            rc, _o, err = run_ps(f"Add-Printer -ConnectionName {ps_quote(name)}", timeout=300)
            rep.log(f"プリンタ接続: {name}" if rc == 0 else f"⚠ プリンタ接続失敗: {name}  {err[:200]}")
        elif str(p.get("PortName", "")).upper() not in VIRTUAL_PORTS:
            rep.log(f"【要対応】プリンタ手動作成: {name}  ドライバ:{p.get('DriverName')}  ポート:{p.get('PortName')}")
    d = data.get("default")
    if d:
        script = ("$n=" + ps_quote(d) + ";"
                  "$p=Get-CimInstance Win32_Printer | Where-Object { $_.Name -eq $n };"
                  "if($p){ Invoke-CimMethod -InputObject $p -MethodName SetDefaultPrinter | Out-Null; 'OK' }"
                  "else{ 'NF' }")
        _rc, out, _err = run_ps(script)
        rep.log(f"既定のプリンタを設定: {d}" if out.strip() == "OK" else f"⚠ 既定プリンタ未設定（見つからない）: {d}")


def restore_netdrives(data, rep: Reporter):
    rep.status("ネットワークドライブを再割り当て中…")
    if is_admin():
        rep.log("※ 管理者権限で実行中のため、ドライブはサインインし直すまでエクスプローラーに表示されない場合があります")
    for d in data:
        letter = d["letter"].rstrip(":") + ":"
        if os.path.exists(letter + "\\"):
            rep.log(f"ネットワークドライブ: {letter} は使用中のためスキップ（{d['path']}）")
            continue
        rc, out = run_cmd(["net", "use", letter, d["path"], "/persistent:yes"])
        rep.log(f"ネットワークドライブ: {letter} → {d['path']}" if rc == 0
                else f"⚠ 割り当て失敗: {letter} → {d['path']}  {out[:200]}")


def restore_env(data, old_prof, new_prof, rep: Reporter):
    rep.status("ユーザー環境変数を復元中…")
    cur = reg_values(winreg.HKEY_CURRENT_USER, "Environment")
    cur_l = {n.lower(): n for n in cur}
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, "Environment", 0,
                            winreg.KEY_READ | winreg.KEY_WRITE) as k:
        for e in data:
            name, typ = e["name"], e["type"]
            val = replace_ci(str(e["value"]), old_prof, new_prof)
            if name.lower() == "path":
                real = cur_l.get("path", name)
                now = str(cur[real][0]) if real in cur else ""
                parts = [x for x in now.split(";") if x]
                have = {x.lower().rstrip("\\") for x in parts}
                add = [x for x in val.split(";") if x and x.lower().rstrip("\\") not in have]
                if add:
                    winreg.SetValueEx(k, real, 0, winreg.REG_EXPAND_SZ, ";".join(parts + add))
                    rep.log(f"環境変数 Path に追記: {';'.join(add)}")
            elif name.lower() in cur_l:
                rep.log(f"環境変数: 既存のためスキップ  {name}")
            else:
                winreg.SetValueEx(k, name, 0, typ, val)
                rep.log(f"環境変数: {name} = {val}")
    broadcast_env_change()


# --------------------------------------------------------------------- UI
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME}  v{APP_VER}")
        self.geometry("940x860")
        self.minsize(820, 720)
        self.q: queue.Queue = queue.Queue()
        self.cancel = threading.Event()
        self.worker: threading.Thread | None = None
        self.manifest = None
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll)

    # ---------- layout
    def _build(self):
        info = system_info()
        top = ttk.Frame(self, padding=(10, 8, 10, 0))
        top.pack(fill="x")
        adm = "管理者: はい" if is_admin() else "管理者: いいえ"
        ttk.Label(top, text=f"PC: {info['computer']}    ユーザー: {info['domain']}\\{info['user']}"
                            f"    {info['os']}    {adm}").pack(side="left")
        if not is_admin():
            ttk.Button(top, text="管理者として再起動", command=self._elevate).pack(side="right")

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="x", padx=10, pady=8)
        self._build_backup(ttk.Frame(self.nb, padding=10))
        self._build_restore(ttk.Frame(self.nb, padding=10))

        bottom = ttk.Frame(self, padding=(10, 0, 10, 10))
        bottom.pack(fill="both", expand=True)
        pr = ttk.Frame(bottom)
        pr.pack(fill="x")
        self.pb = ttk.Progressbar(pr, mode="determinate", maximum=1000)
        self.pb.pack(side="left", fill="x", expand=True)
        self.pct = ttk.Label(pr, text="", width=34, anchor="e")
        self.pct.pack(side="left", padx=6)
        self.b_cancel = ttk.Button(pr, text="中止", command=self.cancel.set, state="disabled")
        self.b_cancel.pack(side="left")
        self.stat = ttk.Label(bottom, text="待機中")
        self.stat.pack(fill="x", pady=(4, 2))
        self.log = scrolledtext.ScrolledText(bottom, height=12, font=("MS Gothic", 10))
        self.log.pack(fill="both", expand=True)

    def _build_backup(self, f):
        self.nb.add(f, text="  退避（旧PC）  ")
        row = ttk.Frame(f)
        row.pack(fill="x")
        ttk.Label(row, text="保存先:").pack(side="left")
        self.dest = tk.StringVar()
        ttk.Entry(row, textvariable=self.dest).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(row, text="参照…", command=self._pick_dest).pack(side="left")

        cols = ttk.Frame(f)
        cols.pack(fill="both", expand=True, pady=(8, 0))
        left = ttk.Frame(cols)
        left.pack(side="left", fill="both", expand=True, padx=(0, 6))
        right = ttk.Frame(cols)
        right.pack(side="left", fill="both", expand=True)

        lf = ttk.LabelFrame(left, text="ユーザーフォルダ", padding=6)
        lf.pack(fill="x")
        self.fvars = {}
        for key, label, en in SHELL_FOLDERS:
            path = shell_folder(key, en)
            v = tk.BooleanVar(value=key != "Favorites")
            self.fvars[key] = v
            mark = "  [OneDrive]" if is_onedrive(path) else ""
            ttk.Checkbutton(lf, text=f"{label}   {path}{mark}", variable=v).pack(anchor="w")
        self.skip_od = tk.BooleanVar(value=True)
        ttk.Checkbutton(lf, text="OneDrive 同期中のフォルダは除外（新PCで再同期される）",
                        variable=self.skip_od).pack(anchor="w", pady=(4, 0))

        cf = ttk.LabelFrame(left, text="追加フォルダ（例: C:\\Work、D:\\データ）", padding=6)
        cf.pack(fill="both", expand=True, pady=(6, 0))
        self.custom = tk.Listbox(cf, height=4)
        self.custom.pack(fill="both", expand=True)
        br = ttk.Frame(cf)
        br.pack(fill="x", pady=(4, 0))
        ttk.Button(br, text="追加…", command=self._add_custom).pack(side="left")
        ttk.Button(br, text="削除", command=self._del_custom).pack(side="left", padx=4)

        self.o = {}

        def cb(parent, key, text, val=True):
            v = tk.BooleanVar(value=val)
            self.o[key] = v
            ttk.Checkbutton(parent, text=text, variable=v).pack(anchor="w")

        af = ttk.LabelFrame(right, text="アプリ設定", padding=6)
        af.pack(fill="x")
        cb(af, "chromium", "Chrome / Edge ブックマーク（全プロファイル）")
        cb(af, "firefox", "Firefox ブックマークのバックアップ")
        cb(af, "sig", "Outlook 署名")
        cb(af, "pst", "Outlook PST ファイル（OST は対象外）")
        cb(af, "sticky", "付箋（Sticky Notes）")
        cb(af, "taskbar", "タスクバーのピン留め")

        sf = ttk.LabelFrame(right, text="環境設定の棚卸し", padding=6)
        sf.pack(fill="x", pady=(6, 0))
        cb(sf, "printers", "プリンタ一覧（共有プリンタは復元時に再接続）")
        cb(sf, "netdrives", "ネットワークドライブ")
        cb(sf, "wifi", "Wi-Fi プロファイル")
        cb(sf, "wifi_key", "   └ パスワードを平文で含める（要管理者・取扱注意）")
        cb(sf, "env", "ユーザー環境変数")
        cb(sf, "certs", "個人証明書（PFX・パスワード保護）")
        cb(sf, "apps", "インストール済みアプリ一覧（レポートのみ）")

        self.b_backup = ttk.Button(f, text="退避を開始", command=self._start_backup)
        self.b_backup.pack(anchor="e", pady=(8, 0))

    def _build_restore(self, f):
        self.nb.add(f, text="  復元（新PC）  ")
        row = ttk.Frame(f)
        row.pack(fill="x")
        ttk.Label(row, text="バックアップ:").pack(side="left")
        self.src = tk.StringVar()
        ttk.Entry(row, textvariable=self.src).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(row, text="参照…", command=self._pick_src).pack(side="left")
        ttk.Button(row, text="読込", command=self._load_manifest).pack(side="left", padx=(4, 0))

        self.minfo = ttk.Label(f, text="PCMigrate_～ フォルダを選択してください", foreground="#666")
        self.minfo.pack(fill="x", pady=(6, 4))
        self.rframe = ttk.LabelFrame(f, text="復元する項目", padding=6)
        self.rframe.pack(fill="x")
        self.rvars = {}

        prow = ttk.Frame(f)
        prow.pack(fill="x", pady=(8, 0))
        ttk.Label(prow, text="既存ファイルの扱い:").pack(side="left")
        self.policy = ttk.Combobox(prow, state="readonly", width=32, values=[p[1] for p in POLICIES])
        self.policy.current(0)
        self.policy.pack(side="left", padx=4)
        self.b_restore = ttk.Button(prow, text="復元を開始", command=self._start_restore)
        self.b_restore.pack(side="right")

    # ---------- handlers
    def _pick_dest(self):
        d = filedialog.askdirectory(title="保存先（外付けドライブ等）を選択")
        if d:
            self.dest.set(os.path.normpath(d))

    def _pick_src(self):
        d = filedialog.askdirectory(title="PCMigrate_～ フォルダを選択")
        if d:
            self.src.set(os.path.normpath(d))
            self._load_manifest()

    def _add_custom(self):
        d = filedialog.askdirectory(title="追加で退避するフォルダ")
        if d:
            d = os.path.normpath(d)
            if d not in self.custom.get(0, "end"):
                self.custom.insert("end", d)

    def _del_custom(self):
        for i in reversed(self.custom.curselection()):
            self.custom.delete(i)

    def _load_manifest(self):
        p = os.path.join(self.src.get().strip(), MANIFEST)
        try:
            man = rjson(p)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(APP_NAME, f"manifest.json を読み込めません。\n{e}")
            return
        self.manifest = man
        for w in self.rframe.winfo_children():
            w.destroy()
        self.rvars = {}
        it = man.get("items", {})
        for key, label in RESTORE_CATS:
            val = it.get(key)
            if not val:
                continue
            detail = ""
            if key == "user_folders":
                names = [e["label"] for e in val.values() if "rel" in e]
                if not names:
                    continue
                detail = f"（{'・'.join(names)}）"
            elif key == "wifi":
                detail = f"（{len(val['profiles'])} 件）"
            elif key == "certs":
                detail = f"（{len(val['list'])} 件）"
            elif isinstance(val, list):
                detail = f"（{len(val)} 件）"
            v = tk.BooleanVar(value=True)
            self.rvars[key] = v
            ttk.Checkbutton(self.rframe, text=label + detail, variable=v).pack(anchor="w")
        if not self.rvars:
            ttk.Label(self.rframe, text="復元できる項目がありません").pack(anchor="w")
        warn = "    ⚠ 途中で中止されたバックアップです" if man.get("incomplete") else ""
        self.minfo.config(text=f"元PC: {man.get('computer')}   ユーザー: {man.get('user')}   "
                               f"作成: {man.get('created')}   {man.get('os')}{warn}",
                          foreground="#b00" if warn else "#000")

    def _start_backup(self):
        if self._busy():
            return
        dest = self.dest.get().strip()
        if not dest or not os.path.isdir(dest):
            messagebox.showwarning(APP_NAME, "保存先フォルダを指定してください。")
            return
        o = {k: v.get() for k, v in self.o.items()}
        opt = {
            "dest": dest,
            "folders": [k for k, v in self.fvars.items() if v.get()],
            "skip_onedrive": self.skip_od.get(),
            "custom": list(self.custom.get(0, "end")),
            **o,
        }
        opt["wifi_key"] = o["wifi"] and o["wifi_key"]
        if opt["certs"]:
            pw = self._ask_pw("PFX を保護するパスワードを入力してください（復元時に必要）", confirm=True)
            if pw is None:
                return
            opt["cert_pw"] = pw
        if not (opt["folders"] or opt["custom"] or any(o.values())):
            messagebox.showwarning(APP_NAME, "退避する項目を選択してください。")
            return
        sysdrv = os.environ.get("SystemDrive", "C:").upper()
        if os.path.splitdrive(os.path.abspath(dest))[0].upper() == sysdrv:
            if not messagebox.askyesno(APP_NAME, f"保存先がシステムドライブ（{sysdrv}）です。\n続行しますか？"):
                return
        self._run(do_backup, opt)

    def _start_restore(self):
        if self._busy():
            return
        if not self.manifest:
            messagebox.showwarning(APP_NAME, "バックアップフォルダを読み込んでください。")
            return
        cats = [k for k, v in self.rvars.items() if v.get()]
        if not cats:
            messagebox.showwarning(APP_NAME, "復元する項目を選択してください。")
            return
        man = self.manifest
        if man.get("user") and man["user"].lower() != os.environ.get("USERNAME", "").lower():
            if not messagebox.askyesno(APP_NAME, f"退避元ユーザー（{man['user']}）と現在のユーザー"
                                                 f"（{os.environ.get('USERNAME')}）が異なります。\n続行しますか？"):
                return
        opt = {"src": self.src.get().strip(), "manifest": man, "cats": cats,
               "policy": POLICIES[self.policy.current()][0]}
        if "certs" in cats and any(c.get("result") == "pfx" for c in man["items"]["certs"]["list"]):
            pw = self._ask_pw("退避時に設定した PFX のパスワードを入力してください")
            if pw is None:
                return
            opt["cert_pw"] = pw
        if "taskbar" in cats and not messagebox.askokcancel(
                APP_NAME, "タスクバーの復元時にエクスプローラーを再起動します。\n開いているフォルダは閉じられます。"):
            return
        self._run(do_restore, opt)

    def _ask_pw(self, prompt, confirm=False):
        while True:
            pw = simpledialog.askstring(APP_NAME, prompt, show="*", parent=self)
            if pw is None:
                return None
            if not pw:
                messagebox.showwarning(APP_NAME, "パスワードを入力してください。")
                continue
            if confirm and simpledialog.askstring(APP_NAME, "確認のためもう一度入力してください",
                                                  show="*", parent=self) != pw:
                messagebox.showwarning(APP_NAME, "パスワードが一致しません。")
                continue
            return pw

    def _run(self, fn, opt):
        self.cancel.clear()
        self.log.delete("1.0", "end")
        self.pb["value"] = 0
        self.pct.config(text="")
        rep = Reporter(self.q)

        def target():
            try:
                msg = fn(opt, rep, self.cancel)
                self.q.put(("done", True, msg))
            except Cancelled:
                rep.log("中止しました")
                self.q.put(("done", False, "中止しました。"))
            except Exception as e:  # noqa: BLE001
                rep.log(traceback.format_exc())
                self.q.put(("done", False, f"エラーで停止しました。\n{e}"))

        self.worker = threading.Thread(target=target, daemon=True)
        self.worker.start()
        self._set_busy(True)

    def _busy(self):
        return self.worker is not None and self.worker.is_alive()

    def _set_busy(self, busy):
        st = "disabled" if busy else "normal"
        self.b_backup.config(state=st)
        self.b_restore.config(state=st)
        self.b_cancel.config(state="normal" if busy else "disabled")

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "log":
                    self.log.insert("end", m[1] + "\n")
                    self.log.see("end")
                elif m[0] == "status":
                    self.stat.config(text=m[1])
                elif m[0] == "prog":
                    done, total = m[1], m[2]
                    if total:
                        self.pb["value"] = min(1000, done * 1000 / total)
                        self.pct.config(text=f"{done * 100 / total:5.1f}%  {fmt_size(done)} / {fmt_size(total)}")
                elif m[0] == "done":
                    self._set_busy(False)
                    self.stat.config(text="完了" if m[1] else "停止")
                    (messagebox.showinfo if m[1] else messagebox.showwarning)(APP_NAME, m[2])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _elevate(self):
        if getattr(sys, "frozen", False):
            exe, params = sys.executable, ""
        else:
            exe, params = sys.executable, f'"{os.path.abspath(sys.argv[0])}"'
        r = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, None, 1)
        if r > 32:
            self.destroy()

    def _on_close(self):
        if self._busy():
            if not messagebox.askyesno(APP_NAME, "処理中です。中止して終了しますか？"):
                return
            self.cancel.set()
            self.worker.join(timeout=5)
        self.destroy()


def main():
    if not IS_WIN:
        print("このツールは Windows 専用です。")
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        pass
    App().mainloop()


if __name__ == "__main__":
    main()
