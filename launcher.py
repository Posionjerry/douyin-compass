"""
抖店罗盘 · 桌面启动器

职责：
  1. 检查服务是否已在运行
  2. 没运行就以隐藏窗口方式启动 Node 服务
  3. 用 Chrome/Edge 的 --app 模式打开独立窗口（无地址栏，像原生应用）

打包：pyinstaller --onefile --noconsole --name douyin-launcher launcher.py
"""
import os
import sys
import time
import socket
import subprocess
import ctypes
import zipfile

PORT = 5178
TITLE = "抖店罗盘 · 成交数据"


def app_dir():
    """exe 所在目录（打包后）或脚本所在目录（开发时）"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


BASE = app_dir()

NODE_MODULES = os.path.join(BASE, "node_modules")
NODE_MODULES_BUNDLE = os.path.join(BASE, "node_modules.bundle.zip")
NODE_MODULES_MARKER = os.path.join(NODE_MODULES, ".bundle_extracted")


def _toast_window():
    """首次解压依赖时弹一个置顶小窗提示进度，自动关闭。返回 Popen 便于解压完关闭。"""
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "Add-Type -AssemblyName System.Drawing; "
        "$f=New-Object Windows.Forms.Form; "
        "$f.Text='抖店罗盘'; $f.Size=New-Object Drawing.Size(470,130); "
        "$f.StartPosition='CenterScreen'; $f.TopMost=$true; "
        "$f.ControlBox=$false; $f.FormBorderStyle='FixedDialog'; "
        "$l=New-Object Windows.Forms.Label; "
        "$l.Text='首次启动：正在解压运行依赖，约 1~2 分钟，请勿关闭程序窗口。'; "
        "$l.AutoSize=$true; $l.Location=New-Object Drawing.Point(20,40); "
        "$l.MaximumSize=New-Object Drawing.Size(430,60); "
        "$f.Controls.Add($l); "
        "$t=New-Object Windows.Forms.Timer; $t.Interval=150000; "
        "$t.Add_Tick({$f.Close()}); $t.Start(); "
        "$f.ShowDialog() | Out-Null"
    )
    try:
        return subprocess.Popen(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
            creationflags=0x00000008,
        )
    except Exception:
        return None


def _has_real_modules(nm):
    for name in ("express", "xlsx", "playwright", "playwright-core"):
        if os.path.isdir(os.path.join(nm, name)):
            return True
    return False


def ensure_node_modules():
    """保证 node_modules 就绪；完整包里它是压成 node_modules.bundle.zip 的，首次启动解压。"""
    if os.path.exists(NODE_MODULES_MARKER):
        return True
    bundle_present = os.path.exists(NODE_MODULES_BUNDLE)
    # 旧版完整包（node_modules 是松散文件、没有 bundle）：直接认定就绪，避免重复解压
    if os.path.isdir(NODE_MODULES) and _has_real_modules(NODE_MODULES) and not bundle_present:
        try:
            open(NODE_MODULES_MARKER, "w").close()
        except Exception:
            pass
        return True
    if not bundle_present:
        return False  # 既没 bundle 又没现成模块，跑不了
    # 首次解压
    win = _toast_window()
    try:
        with zipfile.ZipFile(NODE_MODULES_BUNDLE) as z:
            z.extractall(BASE)
        open(NODE_MODULES_MARKER, "w").close()
        ok = True
    except Exception as e:
        ok = False
        msgbox("解压运行依赖失败：%s\n请重新解压完整包，或联系发送者。" % e, 0x10)
    finally:
        if win is not None:
            try:
                win.terminate()
            except Exception:
                pass
    return ok



def msgbox(text, icon=0x40):
    try:
        ctypes.windll.user32.MessageBoxW(0, text, TITLE, icon)
    except Exception:
        pass


def port_open():
    try:
        with socket.create_connection(("127.0.0.1", PORT), timeout=0.5):
            return True
    except OSError:
        return False


def find_node():
    cands = [
        os.path.join(BASE, "runtime", "node.exe"),
        os.path.join(BASE, "node.exe"),
        r"C:\Users\Administrator\.workbuddy\binaries\node\versions\22.22.2-6\node.exe",
    ]
    for c in cands:
        if os.path.exists(c):
            return c
    return None


def find_browser():
    cands = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    for c in cands:
        if os.path.exists(c):
            return c
    return None


def electron_exe():
    """本地 Electron 运行时（打包时随程序带上，不依赖用户装的浏览器）"""
    for rel in ("runtime/electron/electron.exe", "node_modules/electron/dist/electron.exe"):
        p = os.path.join(BASE, rel.replace("/", os.sep))
        if os.path.exists(p):
            return p
    return None


def open_window():
    """用 Electron 原生窗口显示本地页面；没有 Electron 时回退到系统浏览器 --app 模式。"""
    shell = os.path.join(BASE, "shell", "main.js")
    exe = electron_exe()
    if exe and os.path.exists(shell):
        env = os.environ.copy()
        # 某些环境（如开发工具）设了 ELECTRON_RUN_AS_NODE=1，会让 Electron 退化成纯 node，
        # 表现为 app 是 undefined、窗口起不来。这里显式清掉。
        env.pop("ELECTRON_RUN_AS_NODE", None)
        env["DC_PORT"] = str(PORT)
        flag = os.path.join(BASE, "shell", "quit.flag")
        try:
            if os.path.exists(flag):
                os.remove(flag)
        except Exception:
            pass
        try:
            proc = subprocess.Popen(
                [exe, shell],
                cwd=BASE,
                env=env,
                close_fds=True,
                creationflags=0x00000008,  # DETACHED_PROCESS
            )
            return proc
        except Exception:
            pass
    # 回退：老版浏览器 --app 模式
    url = "http://127.0.0.1:%d/" % PORT
    browser = find_browser()
    if browser:
        try:
            subprocess.Popen(
                [browser, "--app=" + url, "--window-size=1520,980"],
                close_fds=True,
                creationflags=0x00000008,
            )
            return None
        except Exception:
            pass
    os.startfile(url)
    return None


def start_server():
    """启动 Node 服务，返回 Popen（常驻守护用）"""
    node = find_node()
    server = os.path.join(BASE, "server.js")
    if not node:
        msgbox("找不到 node.exe。\n请确认 runtime\\node.exe 存在。", 0x10)
        return None
    if not os.path.exists(server):
        msgbox("找不到 server.js。\n请确认程序文件完整：\n" + BASE, 0x10)
        return None

    env = os.environ.copy()
    nm = os.path.join(BASE, "node_modules")
    if os.path.isdir(nm):
        env["NODE_PATH"] = nm

    CREATE_NO_WINDOW = 0x08000000
    try:
        proc = subprocess.Popen(
            [node, server],
            cwd=BASE,
            env=env,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=CREATE_NO_WINDOW,
            close_fds=True,
        )
    except OSError as e:
        msgbox("启动服务失败：%s" % e, 0x10)
        return None

    for _ in range(90):
        time.sleep(0.4)
        if port_open():
            return proc
        if proc.poll() is not None:   # 进程已退出
            return None
    return None


def main():
    # 完全独立模式：Electron 一个进程同时跑服务 + 窗口，没有独立 node.exe。
    # 已在运行（比如手动 node server.js 调试）：只开窗口，不抢服务。
    if port_open():
        print("服务已在运行，直接打开窗口")
        open_window()
        return

    if not ensure_node_modules():
        msgbox(
            "缺少运行依赖（node_modules），且找不到 node_modules.bundle.zip。\n"
            "请确认收到的是「完整包」并已完整解压，不要只复制部分文件。",
            0x10,
        )
        return

    exe = electron_exe()
    shell = os.path.join(BASE, "shell", "main.js")
    if exe and os.path.exists(shell):
        env = os.environ.copy()
        # 某些环境设了 ELECTRON_RUN_AS_NODE=1，会让 Electron 退化成纯 node 起不来窗口
        env.pop("ELECTRON_RUN_AS_NODE", None)
        nm = os.path.join(BASE, "node_modules")
        if os.path.isdir(nm):
            env["NODE_PATH"] = nm
        env["DC_PORT"] = str(PORT)
        try:
            proc = subprocess.Popen([exe, shell], cwd=BASE, env=env, close_fds=True)
        except OSError as e:
            msgbox("启动应用失败：%s" % e, 0x10)
            return
        # Electron 是主进程：窗口关掉 → server.js 的 SSE 退出逻辑结束它 → 这里跟着返回。
        # launcher 用 proc.wait() 常驻，保证双击 exe 的进程树正常。
        try:
            proc.wait()
        except KeyboardInterrupt:
            pass
        return

    # 回退（没有 Electron 的老包）：独立 node 服务 + 浏览器 --app 窗口
    proc = start_server()
    if not proc:
        msgbox(
            "服务启动失败。可能原因：\n"
            "1. 端口 5178 被其他程序占用\n"
            "2. node_modules 缺失\n"
            "3. 杀毒软件拦截\n\n"
            "可尝试双击「启动.bat」查看具体报错。",
            0x10,
        )
        return
    open_window()
    try:
        proc.wait()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
