"""公开文件敏感信息扫描器。

用法:
  python docs/demo/sensitive_check.py           # 扫描并出报告（退出码 0=通过 / 1=有硬违规）
  python docs/demo/sensitive_check.py --sync    # 依据 public_files.txt 重新生成 public.gitignore

硬违规（必须清零）：本机工作区路径、真实主体黑名单、密钥/口令赋值、手机号、邮箱、身份证号、内网 IP
提示项（人工确认）：其他盘符路径（允许占位符/测试路径/系统字体路径白名单）

真实主体黑名单由本地 .sensitive_local.json 或环境变量 SENSITIVE_EXTRA_BLACKLIST 提供；
两者缺省时仅执行通用规则（CI 兼容）。
"""

import fnmatch
import io
import os
import re
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(os.path.dirname(HERE))
MANIFEST = os.path.join(HERE, "public_files.txt")
PUBLIC_IGNORE_LOCAL = os.path.join(HERE, "public.gitignore")
REPO_IGNORE = os.path.join(BASE, ".gitignore")

def public_ignore_path():
    """白名单文件位置：源仓库用待发布的 docs/demo/public.gitignore；
    公开仓库/干净克隆里不存在它，回退到根 .gitignore（即已发布的白名单）。"""
    return PUBLIC_IGNORE_LOCAL if os.path.exists(PUBLIC_IGNORE_LOCAL) else REPO_IGNORE


def resolve_source(rel):
    """清单条目 → 实际读取的文件（.gitignore 指向白名单文件）"""
    if rel == ".gitignore":
        return os.path.relpath(public_ignore_path(), BASE).replace(os.sep, "/")
    return rel

# ============================================================
# 真实主体黑名单：本地文件 + 环境变量动态加载（源码零硬编码）
# ============================================================
LOCAL_BLACKLIST_FILE = os.path.join(HERE, ".sensitive_local.json")
ENV_BLACKLIST_VAR = "SENSITIVE_EXTRA_BLACKLIST"


def load_blacklist():
    """加载自定义黑名单词（真实主体/内部代号）。

    来源：本地 .sensitive_local.json（{"blacklist": ["词1", ...]}）
    与环境变量 SENSITIVE_EXTRA_BLACKLIST（逗号分隔），合并去重。
    - 两者都没有（如 CI 的干净克隆）→ 返回空列表，仅执行通用规则，不报错；
    - 本地文件存在但格式损坏 → 明确报错并以退出码 1 终止（防止静默失效裸奔）。
    """
    words = []
    if os.path.exists(LOCAL_BLACKLIST_FILE):
        import json
        try:
            with io.open(LOCAL_BLACKLIST_FILE, encoding="utf-8") as f:
                data = json.load(f)
        except ValueError as e:
            print("[!!] 黑名单文件格式损坏: %s（%s）" % (LOCAL_BLACKLIST_FILE, e))
            sys.exit(1)
        if not isinstance(data, dict) or not isinstance(data.get("blacklist"), list):
            print('[!!] 黑名单文件结构不对：应为 {"blacklist": ["词1", "词2", ...]}')
            sys.exit(1)
        words = [str(w).strip() for w in data["blacklist"] if str(w).strip()]
    for w in os.environ.get(ENV_BLACKLIST_VAR, "").split(","):
        if w.strip():
            words.append(w.strip())
    seen, merged = set(), []
    for w in words:
        if w not in seen:
            seen.add(w)
            merged.append(w)
    return merged


def build_hard_patterns(blacklist):
    """按给定黑名单构建硬违规规则表（纯函数，便于测试注入虚构词）。

    注意：blacklist 为空时必须跳过黑名单规则——
    re.compile("") 会匹配一切文本，绝不能生成空正则。
    """
    patterns = [
        ("本机工作区路径", re.compile(r"[A-Za-z]:[\\/]{1,2}(?:coding|Users)[\\/]", re.I)),
    ]
    if blacklist:
        patterns.append(
            ("真实主体/内部代号黑名单",
             re.compile("|".join(re.escape(w) for w in blacklist), re.I))
        )
    patterns.extend([
        ("密钥/口令赋值", re.compile(r"(?:pass" + r"word|sec" + r"ret|tok" + r"en|api[_-]?key|access[_-]?key)\s*[:=]", re.I)),
        ("内部意图词", re.compile(r"DEMO" + r"_GUIDE|面" + r"试|简" + r"历|\b(?:of" + r"fer|re" + r"sume|in" + r"terview)\b", re.I)),
        ("手机号", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
        ("邮箱地址", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")),
        ("身份证号", re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")),
        ("内网 IP", re.compile(r"\b(?:10\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01])|192\.168)\.\d{1,3}\.\d{1,3}\b")),
    ])
    return patterns


BLACKLIST = load_blacklist()
HARD_PATTERNS = build_hard_patterns(BLACKLIST)

DRIVE_PATTERN = re.compile(r"(?<![A-Za-z])([A-Za-z]):[\\/]")
CODE_TOKEN_RE = re.compile(r"\b[A-Z]{1,4}\d[A-Z0-9]{2,}\b")
CODE_ALLOW = {"SHA256", "SHA1", "MD5SUM", "BASE64", "PDF17", "UTF8", "PYMUPDF2"}
DRIVE_ALLOW = [
    "D:\\test\\tt\\pdf",
    "D:\\your_data",
    "D:\\your_work_folder",
    "D:\\work",
    "D:/",
    "C:\\Windows\\Fonts",
    "/usr/share/fonts",
]

TEXT_EXT = {".md", ".json", ".txt", ".py", ".html", ".gitignore", ".js", ".css"}
TEXT_NAMES = {".gitignore", "LICENSE"}

GLOB_GROUPS = [
    ("docs/demo/replay/", ".json"),
    ("docs/demo/assets/", ".png"),
]


def read_manifest():
    entries = []
    with io.open(MANIFEST, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#"):
                entries.append(line)
    return entries


def is_text(path):
    name = os.path.basename(path)
    ext = os.path.splitext(path)[1].lower()
    return ext in TEXT_EXT or name in TEXT_NAMES


def scan_file(rel):
    source_rel = resolve_source(rel)
    full = os.path.join(BASE, source_rel.replace("/", os.sep))
    if not os.path.exists(full):
        return [("MISSING", 0, "清单登记但文件不存在：" + source_rel)], []
    if not is_text(path=source_rel):
        return [], []
    text = io.open(full, encoding="utf-8", errors="replace").read()
    hard, warn = [], []
    for lineno, line in enumerate(text.split("\n"), 1):
        for label, pat in HARD_PATTERNS:
            m = pat.search(line)
            if m:
                hard.append((label, lineno, line.strip()[:120]))
        for m in DRIVE_PATTERN.finditer(line):
            start = max(0, m.start() - 26)
            snippet = line[start:m.end() + 26].strip()
            normalized = line.replace("\\\\", "\\")
            allowed = any(a in line or a in normalized for a in DRIVE_ALLOW)
            warn.append(("允许的占位/系统路径" if allowed else "需人工确认的盘符路径", lineno, snippet))
        for m in CODE_TOKEN_RE.finditer(line):
            if m.group(0).upper() in CODE_ALLOW:
                continue
            start = max(0, m.start() - 20)
            warn.append(("公司代码样式 token", lineno, line[start:m.end() + 20].strip()))
    return hard, warn


def build_gitignore_text(entries):
    """由清单生成 public.gitignore 内容（纯函数，便于校验一致性）"""
    lines = [
        "# ============================================================",
        "# 公开仓库白名单：默认忽略一切，仅放行 public_files.txt 清单内的文件",
        "# 由 docs/demo/sensitive_check.py --sync 自动生成，请勿手改",
        "# ============================================================",
        "",
        "*",
        "!*/",
    ]
    body = []
    grouped = set()
    for rel in entries:
        target = None
        for prefix, ext in GLOB_GROUPS:
            if rel.startswith(prefix) and rel.endswith(ext):
                target = prefix + "*" + ext
                break
        if target:
            if target not in grouped:
                grouped.add(target)
                body.append("!" + target)
        else:
            body.append("!/" + rel if "/" not in rel else "!" + rel)
    return "\n".join(lines + body) + "\n"


def sync_gitignore(entries):
    target = public_ignore_path()
    with io.open(target, "w", encoding="utf-8") as f:
        f.write(build_gitignore_text(entries))
    print("public.gitignore 已生成：", target)
    print("条目数：", len(entries))


def main():
    entries = read_manifest()
    if "--sync" in sys.argv:
        sync_gitignore(entries)
        return

    print("=" * 66)
    print("公开文件敏感扫描 · 清单", len(entries), "个文件")
    print("=" * 66)

    hard_total, warn_total, problems = 0, 0, 0
    for rel in entries:
        hard, warn = scan_file(rel)
        if hard or warn:
            print("\n[" + rel + "]")
        for label, lineno, snippet in hard:
            print("  ✗ 硬违规 [%s] L%d: %s" % (label, lineno, snippet))
            hard_total += 1
        for label, lineno, snippet in warn:
            print("  · 提示  [%s] L%d: %s" % (label, lineno, snippet))
            warn_total += 1
        if any(h[0] == "MISSING" for h in hard):
            problems += 1

    print("\n" + "=" * 66)
    if hard_total == 0:
        print("扫描通过：硬违规 0；提示项 %d（均需人工确认后放行）" % warn_total)
        print("=" * 66)
        return
    print("扫描失败：硬违规 %d，缺失文件 %d" % (hard_total, problems))
    print("=" * 66)
    sys.exit(1)


if __name__ == "__main__":
    main()
