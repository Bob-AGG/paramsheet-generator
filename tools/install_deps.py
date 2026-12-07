# -*- coding: utf-8 -*-
"""自动安装 PyMuPDF —— 按 Python 版本选合适版本，自动换镜像。

用法：  python install_deps.py
退出码：0 成功 / 1 失败
"""
import sys, subprocess, platform

MIRRORS = [
    ("清华", "https://pypi.tuna.tsinghua.edu.cn/simple"),
    ("阿里云", "https://mirrors.aliyun.com/pypi/simple/"),
    ("腾讯", "https://mirrors.cloud.tencent.com/pypi/simple"),
    ("官方", "https://pypi.org/simple"),
]


def pick_pin(v):
    """按 Python 版本返回推荐的 pymupdf 版本约束"""
    if v >= (3, 11):
        return "==2.2"
    if v >= (3, 10):
        return "==1.28.2"
    if v >= (3, 9):
        return "==1.26.5"
    if v >= (3, 8):
        return "==1.24.11"
    if v >= (3, 7):
        return "==1.22.5"
    return None


def run(cmd, quiet=True):
    return subprocess.run(
        cmd,
        stdout=subprocess.DEVNULL if quiet else None,
        stderr=subprocess.DEVNULL if quiet else None,
    ).returncode


def main():
    v = sys.version_info[:2]
    bits = platform.architecture()[0]

    print("=" * 58)
    print("  pdf2md 依赖安装")
    print("=" * 58)
    print("  Python 版本 : %s" % sys.version.split()[0])
    print("  Python 位数 : %s" % bits)
    print("  解释器路径  : %s" % sys.executable)
    print()

    if sys.version_info[0] < 3:
        print("[X] 这是 Python 2，PyMuPDF 不支持。请装 Python 3.10+")
        return 1

    pin = pick_pin(v)
    if pin is None:
        print("[X] Python 版本太低（%s），PyMuPDF 已不支持。" % sys.version.split()[0])
        print("    请安装 Python 3.10 或更高：https://www.python.org/downloads/")
        return 1

    # 已装好？
    if run([sys.executable, "-c", "import fitz"]) == 0:
        print("[OK] PyMuPDF 已经装好了，不用再装。")
        return 0

    print("推荐安装版本：pymupdf%s" % pin)
    if v < (3, 11):
        print("（你的 Python 比 PyMuPDF 最新版要求的 3.11 低，所以装兼容版本）")
    print()

    # 先把 pip 升一下（失败无所谓）
    print("升级 pip ...", end=" ", flush=True)
    run([sys.executable, "-m", "pip", "install", "-U", "pip",
         "--timeout", "30", "-q"])
    print("done")
    print()

    attempts = []
    for name, url in MIRRORS:
        attempts.append((name, url, "pymupdf" + pin))
    # 锁版本全都失败，再试不锁版本的
    for name, url in MIRRORS:
        attempts.append((name, url, "pymupdf"))

    for i, (name, url, pkg) in enumerate(attempts, 1):
        print("[%d/%d] %s  ← %s ..." % (i, len(attempts), pkg, name),
              end=" ", flush=True)
        rc = run([sys.executable, "-m", "pip", "install", pkg,
                  "-i", url, "--timeout", "60", "-q"])
        if rc != 0:
            print("失败")
            continue
        if run([sys.executable, "-c", "import fitz"]) == 0:
            print("成功")
            print()
            print("=" * 58)
            print("  搞定！现在可以把 PDF 拖到 convert.bat 上了")
            print("=" * 58)
            return 0
        print("装上了但导入失败")

    print()
    print("[X] 全部尝试都失败。下面是最后一次的详细报错，请整段发给我：")
    print("-" * 58)
    subprocess.run([sys.executable, "-m", "pip", "install", "pymupdf" + pin,
                    "-i", MIRRORS[0][1], "--timeout", "60"])
    print("-" * 58)
    return 1


if __name__ == "__main__":
    sys.exit(main())
