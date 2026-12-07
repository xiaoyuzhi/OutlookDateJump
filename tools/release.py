#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""发布工具：把 dist/ 下的安装包发到 GitHub / Gitee Releases。

用法（仓库根目录下，或任意目录均可——脚本自己定位仓库根）：

    python tools/release.py                    # 预览：检查一切，但不发布
    python tools/release.py --publish          # 真正发布到两个平台
    python tools/release.py --publish --platform github
    python tools/release.py --tag-prefix v     # 用小写 v（默认大写 V）

做的事（幂等，可反复运行）：

  1. 读仓库根 VERSION（唯一事实来源），推导 tag（默认 `V<version>`，如 V1.4.3）
  2. 从 CHANGELOG.md 抽出 `## [<version>]` 那一节，作为 Release 说明
  3. 校验 dist/ 下两个包存在且能正常解压（不是空壳/半截文件）
  4. 创建并推送 tag（已存在且指向同一提交则跳过）
  5. 创建 Release（已存在则复用，不重复创建）
  6. 上传资产（同名资产已存在则跳过，避免重复上传）

令牌（按顺序取，取到即用）：

  * 环境变量  GITHUB_TOKEN / GH_TOKEN        GitHub  Personal Access Token
  * 环境变量  GITEE_TOKEN                    Gitee   Personal Access Token
  * git 凭据管理器（Windows 上的 GCM）       自动向已保存的 https 凭据兜底

  GitHub token 需要 repo 权限；Gitee token 需要 projects 权限。

安全约定：

  * 令牌只从环境变量 / 凭据管理器读取，绝不写入任何文件，也不回显
  * 输出里只打印前 4 位 + 长度，便于确认"用的是哪个"而不泄露
  * 需要联网的操作全部走 --publish 开关，默认是"预演（dry-run）"

退出码：0 成功；1 失败；2 用法/前置条件错误
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIST = os.path.join(ROOT, "dist")
CHANGELOG = os.path.join(ROOT, "CHANGELOG.md")
VERSION_FILE = os.path.join(ROOT, "VERSION")

# 发布到 Release 的资产（顺序即上传顺序）
ASSET_SUFFIXES = ["-Setup.zip", "-Portable.zip"]

TIMEOUT = 300


# ---------------------------------------------------------------------------
# 控制台编码
# ---------------------------------------------------------------------------
def _init_console():
    """让中文在 Windows 控制台/重定向里都正常显示。

    坑：cp936 控制台下直接 print 中文，或输出被重定向成文件时，
    会抛 UnicodeEncodeError 或变成乱码。这里统一成 UTF-8 并忽略无法编码的字符。
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_init_console()


# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------
def die(msg, code=1):
    print("ERROR: %s" % msg, file=sys.stderr)
    sys.exit(code)


def note(msg):
    print("  %s" % msg)


def sh(cmd, cwd=ROOT, check=True):
    """跑一条命令，返回 (returncode, stdout, stderr)。"""
    p = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    if check and p.returncode != 0:
        die("命令失败: %s\n  stdout: %s\n  stderr: %s"
            % (" ".join(cmd), p.stdout.strip(), p.stderr.strip()))
    return p.returncode, p.stdout, p.stderr


def read_version():
    """读仓库根 VERSION。格式 MAJOR.MINOR.PATCH[-预发布]，与 csproj 保持一致。"""
    if not os.path.isfile(VERSION_FILE):
        die("找不到 VERSION 文件: %s" % VERSION_FILE, 2)
    with open(VERSION_FILE, "r", encoding="utf-8-sig") as f:
        raw = f.read().strip()
    if not re.match(r"^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$", raw):
        die("VERSION 不是合法的 SemVer: %r" % raw, 2)
    return raw


def is_prerelease(version):
    return "-" in version


def extract_changelog_section(version):
    """从 CHANGELOG.md 抽出 `## [<version>]` 那一节的正文（不含标题行）。

    找不到就返回 None——调用方会退化成"无说明"，不阻断发布。
    """
    if not os.path.isfile(CHANGELOG):
        return None
    with open(CHANGELOG, "r", encoding="utf-8-sig") as f:
        lines = f.read().splitlines()

    start = None
    for i, ln in enumerate(lines):
        if re.match(r"^##\s+\[?%s\]?(?:\s|$)" % re.escape(version), ln.strip()):
            start = i + 1
            break
    if start is None:
        return None

    body = []
    for ln in lines[start:]:
        if ln.startswith("## "):
            break
        body.append(ln)
    text = "\n".join(body).strip()
    return text or None


def check_assets(version):
    """校验 dist/ 下的两个包存在、非空、可正常解压。返回 [(路径, 大小)]。"""
    found = []
    for suffix in ASSET_SUFFIXES:
        path = os.path.join(DIST, "OutlookDateJump-v%s%s" % (version, suffix))
        if not os.path.isfile(path):
            die("缺少发布资产: %s\n请先运行 build_publish.cmd 和 make_packages.py" % path, 2)
        size = os.path.getsize(path)
        if size < 4096:
            die("资产体积异常（%d 字节），像是半截文件: %s" % (size, path), 2)
        try:
            with zipfile.ZipFile(path) as z:
                bad = z.testzip()
                if bad is not None:
                    die("zip 内文件损坏: %s -> %s" % (path, bad), 2)
                n = len(z.namelist())
        except zipfile.BadZipFile:
            die("不是合法的 zip: %s" % path, 2)
        if n == 0:
            die("zip 是空的: %s" % path, 2)
        found.append((path, size, n))
    return found


# ---------------------------------------------------------------------------
# 令牌
# ---------------------------------------------------------------------------
def _summarize_token(tok):
    """只在输出里暴露极少量信息，够确认"用的是哪个"即可。"""
    if not tok:
        return "(无)"
    return "%s…（长度 %d）" % (tok[:4], len(tok))


def _from_git_credential(host):
    """向 git 凭据管理器要 host 的 https 凭据（Windows 上通常是 GCM）。

    这是"本机已登录过 Git"时最省事的方式：不需要用户再配环境变量。
    拿不到就返回 None，绝不抛异常打断流程。
    """
    helper = shutil.which("git-credential-manager") or shutil.which("git-credential-manager-core")
    if not helper:
        # GCM 通常不在 PATH，退回到 Git for Windows 的常见安装位置
        for cand in (
            r"C:\Program Files\Git\mingw64\bin\git-credential-manager.exe",
            r"C:\Program Files\Git\mingw64\libexec\git-core\git-credential-manager.exe",
            r"C:\Program Files (x86)\Git\mingw64\bin\git-credential-manager.exe",
        ):
            if os.path.isfile(cand):
                helper = cand
                break
    if not helper:
        return None
    try:
        p = subprocess.run(
            [helper, "get"],
            input="protocol=https\nhost=%s\n\n" % host,
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=60,
        )
        if p.returncode != 0:
            return None
        for ln in p.stdout.splitlines():
            if ln.startswith("password="):
                return ln[len("password="):].strip() or None
    except Exception:
        return None
    return None


def classify_github_token(token):
    """按前缀判断 GitHub 令牌种类。返回 (kind, human, can_scope)。

    GitHub 的令牌前缀是有含义的（官方文档）：
      ghp_        classic personal access token —— 有显式 scopes，可在设置页随时撤销/收窄
      github_pat_ fine-grained PAT             —— 按仓库+权限授权，能设过期（**推荐**）
      gho_        OAuth token（gh CLI / GCM 登录产生）—— 没有可编辑的 scope，
                  也没有单独的"过期时间"设置页；撤销只能通过取消授权
      ghs_        GitHub App 的 server-to-server token（不该出现在开发机凭据里）
      ghu_        GitHub App 的 user-to-server token
    """
    if token.startswith("github_pat_"):
        return "fine-grained", "fine-grained PAT（按仓库授权，可设过期）", True
    if token.startswith("ghp_"):
        return "classic", "classic PAT（有独立 scopes，可在设置页收窄/撤销）", True
    if token.startswith("gho_"):
        return "oauth", "OAuth 令牌（由 gh CLI / Git 凭据管理器登录产生）", False
    if token.startswith("ghs_"):
        return "app-server", "GitHub App server token（不应出现在开发机）", False
    if token.startswith("ghu_"):
        return "app-user", "GitHub App user token", False
    return "unknown", "未知格式", False


def check_github_token(token, src):
    """检查 GitHub 令牌的权限面。

    只做**只读探测**，不发任何写请求。发现问题时打印建议但**不阻断发布**——
    发版本务不该被安全提醒卡住，但用户必须知道风险。

    返回 (ok, scope_info)；ok=False 表示令牌本身不可用（会 die）。
    """
    status, me = http_json("https://api.github.com/user", token, allow_fail=True)
    if status != 200:
        die("GitHub 令牌无效 (HTTP %s): %s"
            % (status, str((me or {}).get("_error", ""))[:300]))

    login = (me or {}).get("login", "?")
    kind, human, can_scope = classify_github_token(token)

    note("令牌身份: %s" % login)
    note("令牌类型: %s" % human)

    # classic PAT 有 X-OAuth-Scopes 头；其他类型没有（fine-grained 用权限模型）
    scopes = _last_response_scopes()
    problems = []

    if kind == "classic" and scopes:
        note("令牌 scopes: %s" % scopes)
        want = {"repo", "workflow", "gist", "admin:org", "admin:public_key",
                "delete_repo", "write:packages", "admin:repo_hook"}
        extra = sorted(set(s.strip() for s in scopes.split(",") if s.strip()) & want)
        # 发版只需要 repo；workflow/gist/admin:* 都是多余的
        redundant = [s for s in extra if s != "repo"]
        if redundant:
            problems.append(
                "scope 过宽：多出 %s。发布只需要 repo，建议改用 fine-grained PAT "
                "并只授权 Contents: Read and write。" % ", ".join(redundant))
    elif kind == "oauth":
        problems.append(
            "这是 OAuth 令牌，权限面由当初授权的 app 决定（通常远超所需），"
            "且没有单独的 scope 和过期设置页，只能通过取消授权撤销。")
    elif kind == "fine-grained":
        note("（fine-grained PAT 的权限按仓库授予，可在设置页核对）")

    if problems:
        bar = "  " + "!" * 64
        print()
        print(bar)
        for p in problems:
            for i, line in enumerate(_wrap_cjk(p, 60)):
                print("  " + ("⚠ 安全提示: " if i == 0 else "           ") + line)
        print("  建议: https://github.com/settings/tokens?type=beta 创建 fine-grained PAT，")
        print("        Repository access 只选本仓库，Permissions 只给")
        print("        Contents: Read and write，并设置较短的过期时间。")
        print("  然后把令牌放进环境变量 GH_TOKEN（优先级高于 git 凭据管理器）：")
        print('        setx GH_TOKEN "github_pat_..."')
        print(bar)

    # 供 publish 复用的上下文
    return {"login": login, "kind": kind, "scopes": scopes}


def _last_response_scopes():
    """从最近一次 http_json 响应里取 X-OAuth-Scopes（由 _record_scopes 存下）。"""
    return _LAST_HEADERS.get("scopes")


def _wrap_cjk(text, width):
    """按显示宽度折行（中文算 2 列）。

    中文排版的三条基本规则，都照顾到：
      * 不让「，。；：、）」等收尾标点落在行首；
      * 不让「（《『「」等起始符号留在行尾（会与其后内容分离）；
      * 不把英文单词/标识符从中间劈开（fine-grained 不该断成 f|ine-grained）。
    """
    NO_LINE_START = "，。；：、）」』》！？%,.;:)]}"
    NO_LINE_END = "（《『「([{"

    def disp(s):
        return sum(2 if ord(c) > 0x2E80 else 1 for c in s)

    out, cur, w = [], "", 0
    for ch in text:
        cw = 2 if ord(ch) > 0x2E80 else 1
        if w + cw > width and cur:
            # 收尾标点：宁可本行超一点，也不让它掉到下一行开头
            if ch in NO_LINE_START:
                cur += ch
                w += cw
                continue
            # 英文/数字串：若断点落在词中间，回退到最近的词边界
            if ch.isalnum() or ch in "-_/.":
                idx = len(cur)
                while idx > 0 and (cur[idx - 1].isalnum() or cur[idx - 1] in "-_/."):
                    idx -= 1
                if 0 < idx < len(cur) and disp(cur[:idx]) >= width * 0.4:
                    carry, cur = cur[idx:], cur[:idx]
                    out.append(cur)
                    cur, w = carry + ch, disp(carry) + cw
                    continue
            # 起始符号不该留在行尾（会与其后的内容分离）
            if cur and cur[-1] in NO_LINE_END:
                moved = cur[-1]
                cur = cur[:-1]
                out.append(cur)
                cur, w = moved + ch, disp(moved) + cw
                continue
            out.append(cur)
            cur, w = ch, cw
        else:
            cur += ch
            w += cw
    if cur:
        out.append(cur)
    return out


def resolve_token(platform):
    """按优先级解析令牌：环境变量 -> （仅 GitHub）git 凭据管理器。

    优先级刻意让环境变量高于凭据管理器：这样你可以只在某个终端里
    临时用一把最小权限的 fine-grained PAT，而不影响 git push 用的登录凭据。

    为什么 Gitee 不走凭据管理器兜底：
      Git 凭据里存的是 **登录密码**，而 Gitee 的 Releases API 只认
      Personal Access Token。拿密码去调必然 401（实测：
      "401 Unauthorized: Access token does not exist"），
      与其给出误导性的失败，不如明确提示用户去生成 token。
    """
    env_names = {
        "github": ["GH_TOKEN", "GITHUB_TOKEN"],
        "gitee": ["GITEE_TOKEN"],
    }[platform]
    for name in env_names:
        v = os.environ.get(name, "").strip()
        if v:
            return v, "env:%s" % name

    if platform == "github":
        # 凭据管理器里可能存的是 PAT，也可能是 gh/GCM 登录产生的 OAuth 令牌；
        # 后者会被 check_github_token 识别并提示。
        v = _from_git_credential("github.com")
        if v:
            return v, "git-credential(github.com)"
    return None, None


# ---------------------------------------------------------------------------
# HTTP（用标准库，避免给贡献者增加 requests 依赖）
# ---------------------------------------------------------------------------
# 最近一次响应的关键头。GitHub 只在响应头里给 classic PAT 的 scopes，
# 而 urllib 的返回值里拿不到头，所以在这里记一笔供 check_github_token 使用。
_LAST_HEADERS = {}


def http_json(url, token, method="GET", payload=None, platform="github",
              extra_headers=None, allow_fail=False):
    """发一个 JSON 请求，返回 (status, dict/list 或 None)。"""
    import urllib.request
    import urllib.error

    headers = {"User-Agent": "OutlookDateJump-release", "Accept": "application/json"}
    if token:
        if platform == "github":
            headers["Authorization"] = "token %s" % token
        else:
            # Gitee 用 access_token 查询参数（见下方 URL 拼装）
            pass
    if extra_headers:
        headers.update(extra_headers)

    actual_url = url
    if platform == "gitee" and token and "access_token=" not in url:
        sep = "&" if "?" in url else "?"
        actual_url = "%s%saccess_token=%s" % (url, sep, token)

    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"

    req = urllib.request.Request(actual_url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
            # 记录 scopes，供权限检查使用（GitHub 特有）
            sc = resp.headers.get("X-OAuth-Scopes")
            if sc is not None:
                _LAST_HEADERS["scopes"] = sc.strip()
            raw = resp.read().decode("utf-8", "replace")
            if not raw.strip():
                return resp.status, None
            return resp.status, json.loads(raw)
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "replace")
        if allow_fail:
            return e.code, {"_error": body}
        die("%s 请求失败 (HTTP %d)\n  %s\n  %s"
            % (platform, e.code, url, body[:800]))
    except Exception as e:
        if allow_fail:
            return 0, {"_error": str(e)}
        die("%s 请求异常: %s\n  %s" % (platform, e, url))


def upload_asset(platform, upload_url, token, file_path, asset_name):
    """上传一个资产文件。返回 True=已上传，False=已存在被跳过。"""
    import urllib.request
    import urllib.error

    with open(file_path, "rb") as f:
        blob = f.read()

    if platform == "github":
        # GitHub 用专门的 uploads 主机，且需带上 name
        url = upload_url.split("{")[0] + "?name=" + urllib.parse.quote(asset_name)
        headers = {
            "Authorization": "token %s" % token,
            "User-Agent": "OutlookDateJump-release",
            "Content-Type": "application/zip",
            "Content-Length": str(len(blob)),
        }
        req = urllib.request.Request(url, data=blob, headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
                json.loads(resp.read().decode("utf-8", "replace"))
                return True
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")
            # 422 + already_exists 视为"已上传过"
            if e.code == 422 and "already_exists" in body:
                note("已存在，跳过: %s" % asset_name)
                return False
            die("上传失败 (HTTP %d): %s\n  %s" % (e.code, asset_name, body[:600]))
    else:
        # Gitee 用 multipart/form-data
        boundary = "----ODJBoundary" + os.urandom(8).hex()
        head = (
            "--%s\r\n"
            'Content-Disposition: form-data; name="file"; filename="%s"\r\n'
            "Content-Type: application/zip\r\n\r\n" % (boundary, asset_name)
        ).encode("utf-8")
        tail = ("\r\n--%s--\r\n" % boundary).encode("utf-8")
        body = head + blob + tail
        headers = {
            "User-Agent": "OutlookDateJump-release",
            "Content-Type": "multipart/form-data; boundary=%s" % boundary,
            "Content-Length": str(len(body)),
        }
        req = urllib.request.Request(upload_url, data=body, headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
                json.loads(resp.read().decode("utf-8", "replace"))
                return True
        except urllib.error.HTTPError as e:
            b = e.read().decode("utf-8", "replace")
            # Gitee 对重名附件会报错；宽松处理成"已存在"
            if "already" in b.lower() or "exist" in b.lower():
                note("已存在，跳过: %s" % asset_name)
                return False
            die("上传失败 (HTTP %d): %s\n  %s" % (e.code, asset_name, b[:600]))
    return True


# ---------------------------------------------------------------------------
# git
# ---------------------------------------------------------------------------
def repo_slug(remote_name):
    """从远程 URL 解析 (owner, repo)。支持 https 与 ssh 两种写法。"""
    rc, out, _ = sh(["git", "remote", "get-url", remote_name], check=False)
    if rc != 0 or not out.strip():
        return None
    url = out.strip()
    m = re.search(r"[/:]([^/:]+)/([^/]+?)(?:\.git)?$", url)
    if not m:
        return None
    return m.group(1), m.group(2)


def head_sha():
    _, out, _ = sh(["git", "rev-parse", "HEAD"])
    return out.strip()


def tag_exists(tag):
    rc, _, _ = sh(["git", "rev-parse", "-q", "--verify", "refs/tags/%s" % tag], check=False)
    return rc == 0


def tag_sha(tag):
    """取 tag 指向的提交（对 annotated tag 解引用）。"""
    rc, out, _ = sh(["git", "rev-parse", "--verify", "-q", "%s^{commit}" % tag], check=False)
    return out.strip() if rc == 0 else None


def ensure_tag(tag, publish, changelog_note):
    """确保本地有 tag 并已推送。

    tag 已存在但指向别的提交时**只警告不报错**：tag 一旦发布就不该移动，
    但版本发布之后往往还会有文档/工具类提交（例如给同一版本补一个资产）。
    这种情况应当继续走"复用已有 Release + 跳过已有资产"的幂等路径，
    而不是把用户挡在门外。
    """
    want = head_sha()
    if tag_exists(tag):
        got = tag_sha(tag)
        if got and got != want:
            note("注意: tag %s 已存在于提交 %s（当前 HEAD 是 %s）"
                 % (tag, got[:7], want[:7]))
            note("      将复用该 tag，不移动它（tag 一旦发布就不该改写）。")
            note("      若这些新提交需要单独发版，请先递增 VERSION。")
        else:
            note("tag 已存在且指向当前提交: %s" % tag)
    else:
        # annotated tag，附一句发布说明
        msg = changelog_note or ("Release %s" % tag)
        # tag message 不适合太长，取前几行
        short = "\n".join(msg.splitlines()[:6]).strip() or ("Release %s" % tag)
        if publish:
            sh(["git", "tag", "-a", tag, "-m", short])
            note("已创建 tag: %s" % tag)
        else:
            note("[dry-run] 将创建 tag: %s" % tag)

    # 推送 tag（两个远程都推，任一失败不致命——用户可能只用一个仓库）
    if publish:
        for remote in ("origin", "gitee"):
            rc, _, err = sh(["git", "push", remote, tag], check=False)
            if rc == 0:
                note("已推送 tag 到 %s" % remote)
                continue
            last = err.strip().splitlines()[-1] if err.strip() else ""
            # 区分"远程不存在"和"凭据失效"：后者的原始报错是裸 403，很容易被误读
            if "403" in last or "401" in last or "Authentication" in last.lower():
                note("推送 tag 到 %s 失败：凭据无效或已过期（HTTP 403/401）" % remote)
                hint = _credential_hint(remote)
                if hint:
                    note("  " + hint)
            elif "does not appear to be a git repository" in last or "Could not read" in last:
                note("推送 tag 到 %s 跳过：该远程未配置或不可达" % remote)
            else:
                note("推送 tag 到 %s 未成功: %s" % (remote, last))
    else:
        note("[dry-run] 将推送 tag 到 origin / gitee")


def _credential_hint(remote):
    """针对凭据失效给出可执行的下一步，而不是让用户对着 403 发愣。"""
    url = ""
    rc, out, _ = sh(["git", "remote", "get-url", remote], check=False)
    if rc == 0:
        url = out.strip()
    if "gitee" in url:
        return ("Gitee 凭据已失效（常见于更换或删除了旧令牌）。可以：\n"
                "          1) 重新执行一次 git push 并按提示登录/输入新令牌，凭据会被记住；\n"
                "          2) 或设 GITEE_TOKEN 环境变量只给本脚本用。")
    if "github" in url:
        return ("GitHub 凭据已失效。可重新 git push 触发登录，"
                "或设 GH_TOKEN 环境变量。")
    return "请检查该远程的登录凭据。"


# ---------------------------------------------------------------------------
# 各平台发布
# ---------------------------------------------------------------------------
def publish_github(version, tag, changelog, assets, publish):
    token, src = resolve_token("github")
    if not token:
        note("未找到 GitHub 令牌，跳过 GitHub（可设 GH_TOKEN 环境变量）")
        return None
    slug = repo_slug("origin")
    if not slug:
        note("无法解析 origin 远程地址，跳过 GitHub")
        return None
    owner, repo = slug
    api = "https://api.github.com/repos/%s/%s" % (owner, repo)
    note("GitHub: %s/%s  令牌来自 %s" % (owner, repo, src))

    # 令牌自检 + 权限面检查（只读，发现问题只提示不阻断）
    check_github_token(token, src)

    # 查已有 Release
    status, rel = http_json("%s/releases/tags/%s" % (api, tag), token, allow_fail=True)
    if status == 200 and rel:
        note("Release 已存在，复用: %s" % rel.get("html_url"))
    else:
        if not publish:
            note("[dry-run] 将创建 Release: tag=%s name=OutlookDateJump" % tag)
            rel = None
        else:
            payload = {
                "tag_name": tag,
                "name": "OutlookDateJump",
                "body": changelog or ("Release %s" % tag),
                "draft": False,
                "prerelease": is_prerelease(version),
            }
            _, rel = http_json("%s/releases" % api, token, method="POST", payload=payload)
            note("已创建 Release: %s" % rel.get("html_url"))

    if rel is None:
        return {"platform": "github", "url": "(dry-run)", "uploaded": 0}

    # 上传资产
    existing = {a.get("name") for a in (rel.get("assets") or [])}
    uploaded = 0
    for path, size, _n in assets:
        name = os.path.basename(path)
        if name in existing:
            note("资产已存在，跳过: %s" % name)
            continue
        if not publish:
            note("[dry-run] 将上传 %s (%.0f KB)" % (name, size / 1024.0))
            continue
        if upload_asset("github", rel["upload_url"], token, path, name):
            note("已上传 %s (%.0f KB)" % (name, size / 1024.0))
            uploaded += 1
    return {"platform": "github", "url": rel.get("html_url"), "uploaded": uploaded}


def publish_gitee(version, tag, changelog, assets, publish):
    token, src = resolve_token("gitee")
    if not token:
        note("未找到 Gitee 令牌，跳过 Gitee（可设 GITEE_TOKEN 环境变量）")
        return None
    slug = repo_slug("gitee")
    if not slug:
        note("无法解析 gitee 远程地址，跳过 Gitee")
        return None
    owner, repo = slug
    api = "https://gitee.com/api/v5/repos/%s/%s" % (owner, repo)
    note("Gitee: %s/%s  令牌来自 %s" % (owner, repo, src))

    # 令牌自检
    status, me = http_json("https://gitee.com/api/v5/user", token, platform="gitee",
                           allow_fail=True)
    if status != 200:
        die("Gitee 令牌无效 (HTTP %s): %s\n"
            "  Gitee 令牌可能已过期或被删除。请到\n"
            "  https://gitee.com/profile/personal_access_tokens 重新生成（需 projects 权限），\n"
            "  然后设置为环境变量：setx GITEE_TOKEN \"<新令牌>\"\n"
            "  （setx 只影响新开的终端；当前窗口可用 $env:GITEE_TOKEN=\"...\" 临时生效）"
            % (status, (me or {}).get("_error", "")[:300]))
    note("令牌身份: %s" % (me or {}).get("login", "?"))

    # 查已有 Release（Gitee 没有 "按 tag 查" 的接口，只能拉列表比对）
    status, rels = http_json("%s/releases?per_page=100" % api, token, platform="gitee",
                             allow_fail=True)
    rel = None
    if status == 200 and isinstance(rels, list):
        for r in rels:
            if r.get("tag_name") == tag:
                rel = r
                break
    if rel:
        note("Release 已存在，复用: id=%s" % rel.get("id"))
    else:
        if not publish:
            note("[dry-run] 将创建 Release: tag=%s name=OutlookDateJump" % tag)
        else:
            payload = {
                "tag_name": tag,
                "name": "OutlookDateJump",
                "body": changelog or ("Release %s" % tag),
                "prerelease": is_prerelease(version),
                "target_commitish": "main",
            }
            _, rel = http_json("%s/releases" % api, token, method="POST",
                               payload=payload, platform="gitee")
            note("已创建 Release: id=%s" % rel.get("id"))

    if rel is None:
        return {"platform": "gitee", "url": "(dry-run)", "uploaded": 0}

    existing = {a.get("name") for a in (rel.get("assets") or [])}
    uploaded = 0
    for path, size, _n in assets:
        name = os.path.basename(path)
        if name in existing:
            note("资产已存在，跳过: %s" % name)
            continue
        if not publish:
            note("[dry-run] 将上传 %s (%.0f KB)" % (name, size / 1024.0))
            continue
        upload_url = "%s/releases/%s/attach_files" % (api, rel.get("id"))
        if upload_asset("gitee", upload_url, token, path, name):
            note("已上传 %s (%.0f KB)" % (name, size / 1024.0))
            uploaded += 1
    return {"platform": "gitee", "url": rel.get("html_url") or
            "https://gitee.com/%s/%s/releases/tag/%s" % (owner, repo, tag),
            "uploaded": uploaded}


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(
        description="把 dist/ 下的安装包发布到 GitHub / Gitee Releases",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    ap.add_argument("--publish", action="store_true",
                    help="真正执行发布（默认只预演检查）")
    ap.add_argument("--platform", choices=["all", "github", "gitee"], default="all",
                    help="发布到哪个平台（默认 all）")
    ap.add_argument("--tag-prefix", default="V",
                    help="tag 前缀（默认 V，即 V1.4.3）")
    ap.add_argument("--note", default=None,
                    help="覆盖 Release 说明（默认取 CHANGELOG 对应版本那一节）")
    args = ap.parse_args()

    # 必须在 git 仓库里跑
    rc, _, _ = sh(["git", "rev-parse", "--is-inside-work-tree"], check=False)
    if rc != 0:
        die("当前目录不是 git 仓库: %s" % ROOT, 2)

    version = read_version()
    tag = "%s%s" % (args.tag_prefix, version)
    changelog = args.note or extract_changelog_section(version)

    print("=" * 68)
    print("版本     : %s" % version)
    print("tag      : %s" % tag)
    print("提交     : %s" % head_sha()[:7])
    print("模式     : %s" % ("发布 PUBLISH" if args.publish else "预演 DRY-RUN（加 --publish 才会真正发布）"))
    print("=" * 68)

    if changelog:
        first = changelog.splitlines()[0].strip() if changelog.splitlines() else ""
        print("说明来源 : CHANGELOG.md（%d 行，首行：%s）" % (len(changelog.splitlines()), first))
    else:
        print("说明来源 : 无（CHANGELOG.md 里没有 %s 这一节，将用占位说明）" % version)

    # 工作区必须干净，避免把未提交的改动发出去
    rc, porcelain, _ = sh(["git", "status", "--porcelain"], check=False)
    if rc == 0 and porcelain.strip():
        print()
        print("警告：工作区有未提交改动：")
        for ln in porcelain.strip().splitlines()[:10]:
            print("   %s" % ln)
        if args.publish:
            die("发布前请先提交或清理工作区。", 2)
        print("（预演模式继续；正式发布会被拒绝）")

    print("\n[1/3] 校验发布资产")
    assets = check_assets(version)
    for path, size, n in assets:
        note("%-52s %7.0f KB  %d 项" % (os.path.basename(path), size / 1024.0, n))

    print("\n[2/3] 处理 tag")
    ensure_tag(tag, args.publish, changelog)

    print("\n[3/3] 发布到 Releases")
    results = []
    failed = []

    def run(platform, fn):
        """单平台失败不应拖垮另一个平台——先跑完，最后统一汇总。"""
        try:
            results.append(fn(version, tag, changelog, assets, args.publish))
        except SystemExit as e:
            # die() 走的是 SystemExit；记下来继续，避免 GitHub 成功却因 Gitee
            # 令牌失效而看不到任何结果。
            failed.append((platform, str(e.code) if e.code else "1"))

    if args.platform in ("all", "github"):
        run("github", publish_github)
    if args.platform in ("all", "gitee"):
        run("gitee", publish_gitee)

    print("\n" + "=" * 68)
    ok = False
    for r in results:
        if not r:
            continue
        ok = True
        print("%-8s %s" % (r["platform"], r["url"]))
    if failed:
        for name, _c in failed:
            print("%-8s 失败（详见上方错误）" % name)
    if not ok:
        print("没有任何平台完成发布（缺令牌、令牌失效或远程地址未配置）。")
        print("提示：设 GH_TOKEN / GITEE_TOKEN 环境变量后重试。")
        print("=" * 68)
        return 2
    print("=" * 68)
    if not args.publish:
        print("\n以上为预演结果。确认无误后加 --publish 真正发布。")
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
