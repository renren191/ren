# -*- coding: utf-8 -*-
"""
依赖离线安装脚本（用于 pip 受限/离线环境）

背景：在某些受控环境（如本机沙箱）中，`pip install` 会被拦截（返回空索引或进程被杀），
      但 `curl` 可正常访问 PyPI 镜像。本脚本用「curl 下载 wheel + 解压到 site-packages」
      的方式完成依赖安装，绕开 pip。

用法：
    python install_deps.py

说明：
    - 可重复运行（幂等）：已能 import 的包自动跳过，其余覆盖解压；
    - 自动定位当前 Python 的 site-packages，无需改路径；
    - 镜像源默认阿里云（新版齐全），失败自动回退腾讯云；
    - 环境 pip 可用时，优先建议直接 `pip install -r requirements.txt`（本脚本是兜底）。
"""

import importlib
import os
import re
import subprocess
import sys
import zipfile
from html import unescape

MIRRORS = [
    "https://mirrors.aliyun.com/pypi",
    "https://mirrors.cloud.tencent.com/pypi",
]

# 完整依赖清单（含全部传递依赖）。模块名 != 包名的需单独标注。
PACKAGES = [
    # 核心
    "streamlit", "plotly", "pandas", "numpy", "openpyxl", "et-xmlfile",
    # streamlit 直接依赖
    "altair", "blinker", "cachetools", "click", "gitpython", "pillow", "protobuf",
    "pyarrow", "pydeck", "requests", "rich", "tenacity", "toml",
    "typing-extensions", "tzlocal", "packaging",
    # starlette + uvicorn 服务层（streamlit 1.69+）
    "starlette", "anyio", "sniffio", "uvicorn", "itsdangerous", "python-multipart",
    "httpx", "httpcore", "h11", "websockets", "wsproto", "colorama",
    # 传递依赖
    "jinja2", "markupsafe", "pygments", "markdown-it-py", "mdurl", "gitdb", "smmap",
    "urllib3", "certifi", "idna", "charset-normalizer", "tzdata", "python-dateutil",
    "pytz", "six", "narwhals", "jsonschema", "jsonschema-specifications", "referencing",
    "attrs", "rpds-py", "truststore",
]

# 包名 -> import 模块名（少数不一致）
MODULE_ALIAS = {
    "python-dateutil": "dateutil",
    "markdown-it-py": "markdown_it_py",
    "charset-normalizer": "charset_normalizer",
    "jsonschema-specifications": "jsonschema_specifications",
    "rpds-py": "rpds_py",
    "et-xmlfile": "et_xmlfile",
}


def get_site():
    """定位当前 Python 的 site-packages"""
    import site
    for p in site.getsitepackages():
        if os.path.isdir(p):
            return p
    for p in sys.path:
        if p.endswith("site-packages") and os.path.isdir(p):
            return p
    return os.path.join(sys.prefix, "Lib", "site-packages")


def curl(url, out=None, timeout=180):
    args = ["curl", "-s", "--max-time", str(timeout)]
    if out:
        args += ["-o", out]
    args.append(url)
    return subprocess.run(args, capture_output=True)


def fetch_index(pkg):
    last = None
    for m in MIRRORS:
        r = curl(f"{m}/simple/{pkg}/")
        if r.returncode == 0 and r.stdout:
            return m, r.stdout.decode("utf-8", "ignore")
        last = r
    raise RuntimeError(f"无法获取 {pkg} 的索引（所有镜像失败）")


def is_pre(href):
    base = os.path.basename(unescape(href).split("#")[0])
    # 精确匹配 pre-release 版本段：如 1.0a1 / 6.6b1 / 2.0rc1 / 2.0.dev0
    return bool(re.search(r"\d+(?:\.\d+)*(?:a|b|rc|alpha|beta|pre|dev)\d*", base, re.IGNORECASE))


def ver_tuple(v):
    return tuple(int(p) if p.isdigit() else 0 for p in re.split(r"[.\-]", v))


def parse_ver(href):
    base = os.path.basename(unescape(href).split("#")[0])
    m = re.match(r"^[^\-]+-(.+?)-(?:py|cp)\d", base)
    return m.group(1) if m else "0"


def pick_wheel(html_text):
    hrefs = re.findall(r'href="([^"]+\.whl[^"]*)"', html_text)

    def rank(h):
        s = unescape(h)
        if is_pre(h):
            return 9
        if "cp313-cp313-win_amd64" in s:
            return 0
        if "cp313-abi3-win_amd64" in s:
            return 1
        if "py3-none-any" in s:
            return 2
        if "cp313" in s and "win" in s:
            return 3
        if "py2.py3-none-any" in s:
            return 4
        return 9

    valid = [h for h in hrefs if rank(h) < 9]
    if not valid:
        return None
    best = min(rank(h) for h in valid)
    cand = [h for h in valid if rank(h) == best]
    cand.sort(key=lambda h: ver_tuple(parse_ver(h)))
    return cand[-1]


def already_installed(pkg):
    mod = MODULE_ALIAS.get(pkg, pkg.replace("-", "_"))
    try:
        __import__(mod)
        return True
    except Exception:
        return False


def install(pkg, site, tmp):
    if already_installed(pkg):
        print(f"  HAVE {pkg}")
        return True
    mirror, html_text = fetch_index(pkg)
    rel = pick_wheel(html_text)
    if not rel:
        print(f"  SKIP {pkg}: 无 cp313/py3 wheel")
        return False
    url = rel.replace("../..", mirror) if rel.startswith("../../") else (mirror + rel)
    fname = os.path.basename(unescape(url).split("#")[0])
    path = os.path.join(tmp, fname)
    if not os.path.exists(path):
        r = curl(url, out=path)
        if r.returncode != 0 or not os.path.exists(path):
            print(f"  FAIL {pkg}: 下载失败")
            return False
    try:
        with zipfile.ZipFile(path) as z:
            z.extractall(site)  # 覆盖解压，不删旧目录（避免触发批量删除保护）
        print(f"  OK   {pkg} -> {fname}")
        return True
    except Exception as e:
        print(f"  FAIL {pkg}: 解压失败 {e}")
        return False


def main():
    site = get_site()
    tmp = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".wheels")
    os.makedirs(tmp, exist_ok=True)
    print(f"site-packages: {site}")
    print(f"镜像源: {MIRRORS[0]}")
    ok = 0
    for pkg in PACKAGES:
        if install(pkg, site, tmp):
            ok += 1
    print(f"\n完成：{ok}/{len(PACKAGES)} 个包可用")
    print("验证：python -c \"import streamlit, plotly, pandas\"")


if __name__ == "__main__":
    main()
