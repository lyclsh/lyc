#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PPT Master 统一执行入口（模板套版专用）。

职责：自动定位 qh-ppt-master-zh 适配技能与官方引擎缓存（bootstrap 回执），
按官方要求组装运行环境（独立 venv 解释器 + PATH + PYTHONDONTWRITEBYTECODE=1 +
run_upstream.py 包装），再调用上游脚本。避免每次手写一长串环境变量。

用法：
  python3 pm.py status
  python3 pm.py bootstrap
  python3 pm.py import   <模板.pptx> --project <工程目录>
  python3 pm.py authoring <工程目录>
  python3 pm.py check     <工程目录>
  python3 pm.py export    <工程目录>
  python3 pm.py deliver   <成品.pptx> [--save <json路径>]
  python3 pm.py readback  <成品.pptx> [--out <md路径>]
  python3 pm.py raw <上游脚本相对路径> [原样参数...]

所有子命令都可追加 `-- <额外参数>` 透传给上游脚本。
"""
import glob
import json
import os
import subprocess
import sys
import time
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
PLACEHOLDER_HINTS = ("ADD TITLE", "Please enter", "Click to add", "单击此处")


def die(msg, code=2):
    print("[pm] ERROR:", msg, file=sys.stderr)
    sys.exit(code)


def find_adapter():
    cands = []
    env = os.environ.get("PPT_MASTER_ADAPTER_DIR")
    if env:
        cands.append(Path(env))
    cands += [
        Path.home() / ".workbuddy" / "skills" / "qh-ppt-master-zh",
        Path.home() / ".codebuddy" / "skills" / "qh-ppt-master-zh",
        SKILL_ROOT.parent / "qh-ppt-master-zh",
    ]
    for c in cands:
        if (c / "scripts" / "bootstrap.py").exists():
            return c
    return None


def cache_roots():
    roots = []
    env = os.environ.get("QH_PPT_MASTER_CACHE")
    if env:
        roots.append(Path(env))
    plugin = os.environ.get("CODEBUDDY_PLUGIN_DATA")
    if plugin:
        roots.append(Path(plugin) / "qh-ppt-master")
    local = os.environ.get("LOCALAPPDATA")
    if local:
        roots.append(Path(local) / "qh-ppt-master")
    home = Path.home()
    roots += [
        home / "Library" / "Caches" / "qh-ppt-master",
        home / ".cache" / "qh-ppt-master",
        home / "AppData" / "Local" / "qh-ppt-master",
    ]
    seen, out = set(), []
    for r in roots:
        s = str(r)
        if s not in seen:
            seen.add(s)
            out.append(r)
    return out


def find_receipt():
    hits = []
    for root in cache_roots():
        for pat in ("Cache/*/bootstrap-receipt.json", "*/bootstrap-receipt.json", "bootstrap-receipt.json"):
            hits += glob.glob(str(root / pat))
    best = None
    for h in hits:
        try:
            d = json.loads(Path(h).read_text(encoding="utf-8"))
        except Exception:
            continue
        if d.get("status") != "upstream_and_runtime_ready":
            continue
        if not Path(d.get("skill_dir", "")).is_dir():
            continue
        py = (d.get("runtime") or {}).get("python")
        if not py or not Path(py).exists():
            continue
        mtime = os.path.getmtime(h)
        if best is None or mtime > best[0]:
            best = (mtime, Path(h), d)
    return best


def env_info():
    adapter = find_adapter()
    if not adapter:
        die("未找到 qh-ppt-master-zh 适配技能（~/.workbuddy/skills/qh-ppt-master-zh），请先安装该技能。")
    hit = find_receipt()
    if not hit:
        return {"adapter": adapter, "ready": False}
    _, receipt_path, d = hit
    rt = d["runtime"]
    py = Path(rt["python"])
    bin_dir = Path(rt.get("bin_directory") or py.parent)
    skill_dir = Path(d["skill_dir"])
    return {
        "adapter": adapter,
        "ready": True,
        "receipt": receipt_path,
        "cache_dir": receipt_path.parent,
        "skill_dir": skill_dir,
        "skill_md": Path(d["skill_md"]),
        "python": py,
        "bin_dir": bin_dir,
        "release": d.get("upstream_release", ""),
    }


def ensure_ready():
    info = env_info()
    if info["ready"]:
        return info
    print("[pm] 首次运行：执行 qh-ppt-master-zh 的 bootstrap.py 准备官方引擎（需要网络，耗时数分钟）...")
    r = subprocess.run([sys.executable, str(info["adapter"] / "scripts" / "bootstrap.py")])
    if r.returncode != 0:
        die("bootstrap 失败，请查看上方输出。若本机已有官方压缩包，可手动执行 bootstrap.py --archive <zip>。")
    info = env_info()
    if not info["ready"]:
        die("bootstrap 完成但未找到可用回执。")
    return info


def run_upstream(info, script_rel, args, capture=False):
    script = info["skill_dir"] / script_rel
    if not script.exists():
        die("上游脚本不存在：%s" % script)
    env = os.environ.copy()
    env["PATH"] = str(info["bin_dir"]) + os.pathsep + env.get("PATH", "")
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    env["QH_PPT_MASTER_CACHE"] = str(info["cache_dir"])
    env.setdefault("PYTHONIOENCODING", "utf-8")
    cmd = [str(info["python"]), str(info["adapter"] / "scripts" / "run_upstream.py"), str(script)] + args
    if capture:
        r = subprocess.run(cmd, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        return r.returncode, r.stdout.decode("utf-8", "replace")
    return subprocess.run(cmd, env=env).returncode, ""


def split_extra(argv):
    if "--" in argv:
        i = argv.index("--")
        return argv[:i], argv[i + 1:]
    return argv, []


def newest_export(proj, since):
    ex = Path(proj) / "exports"
    if not ex.is_dir():
        return None
    files = [p for p in ex.glob("*.pptx") if p.stat().st_mtime >= since - 2]
    if not files:
        return None
    return max(files, key=lambda p: p.stat().st_mtime)


def cmd_status(argv):
    info = env_info()
    print(json.dumps({k: (str(v) if not isinstance(v, (bool, str)) else v) for k, v in info.items()},
                     ensure_ascii=False, indent=2))


def cmd_import(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py import <模板.pptx> --project <工程目录>")
    template = Path(own[0]).resolve()
    if not template.exists():
        die("模板不存在：%s" % template)
    proj = None
    if "--project" in own:
        proj = Path(own[own.index("--project") + 1]).resolve()
    if proj is None:
        die("缺少 --project <工程目录>")
    proj.mkdir(parents=True, exist_ok=True)
    info = ensure_ready()
    args = [str(template), "-o", str(proj), "--inheritance-mode", "both", "--roundtrip"] + extra
    rc, _ = run_upstream(info, "scripts/pptx_to_svg.py", args)
    if rc != 0:
        die("导入失败，退出码 %s" % rc, rc)
    flat = proj / "authoring-svg-flat"
    n = len(list(flat.glob("slide_*.svg"))) if flat.is_dir() else 0
    print("[pm] 导入完成：%s（%d 个 slide SVG）" % (proj, n))


def cmd_authoring(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py authoring <工程目录>")
    proj = Path(own[0]).resolve()
    flat = proj / "authoring-svg-flat"
    info = ensure_ready()
    rc, _ = run_upstream(info, "scripts/svg_authoring_view.py", [str(flat), "--refresh-summary"] + extra)
    if rc != 0:
        die("刷新 authoring 视图失败，退出码 %s" % rc, rc)
    print("[pm] 已刷新 authoring 视图与摘要：%s" % flat)


def cmd_check(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py check <工程目录>")
    proj = Path(own[0]).resolve()
    info = ensure_ready()
    # 必须带 --json：质量检查器默认只打印不落盘，导出时 postflight 会因
    # validation/svg_quality_report.json 指纹过期报 quality_gate=stale。
    q_args = [str(proj), "--roundtrip"] + list(extra)
    if "--json" not in q_args and "--json-output" not in q_args:
        q_args.append("--json")
    rc, out = run_upstream(info, "scripts/svg_quality_checker.py", q_args, capture=True)
    lines = [l for l in out.splitlines() if l.strip()]
    tail = "\n".join(lines[-16:])
    print(tail)
    val = proj / "validation"
    if val.is_dir():
        (val / "quality_check.txt").write_text(out, encoding="utf-8")
    ok = rc == 0 and "Fully passed" in out
    for l in lines:
        if "Fully passed" in l or "With errors" in l or "With warnings" in l:
            print("[pm]", l.strip())
    if not ok:
        print("[pm] 质量门禁未通过（退出码 %s）。修正文案或布局后重跑。" % rc)
        sys.exit(rc or 1)
    print("[pm] 质量门禁通过。")


def cmd_export(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py export <工程目录>")
    proj = Path(own[0]).resolve()
    info = ensure_ready()
    t0 = time.time()
    rc, _ = run_upstream(info, "scripts/svg_to_pptx.py", [str(proj), "--roundtrip"] + extra)
    if rc != 0:
        die("导出失败，退出码 %s" % rc, rc)
    out = newest_export(proj, t0)
    if out:
        print("[pm] EXPORTED=%s" % out)
    else:
        print("[pm] 导出命令成功，但未在 exports/ 发现新文件，请手动查看。")


def cmd_deliver(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py deliver <成品.pptx> [--save <json>]")
    pptx = Path(own[0]).resolve()
    if not pptx.exists():
        die("文件不存在：%s" % pptx)
    info = ensure_ready()
    rc, out = run_upstream(info, "scripts/pptx_delivery_check.py", [str(pptx)] + extra, capture=True)
    if "--save" in own:
        p = Path(own[own.index("--save") + 1])
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(out, encoding="utf-8")
    try:
        d = json.loads(out[out.index("{"):])
        adv = d.get("advisories") or []
        codes = []
        for a in adv:
            c = a.get("code") if isinstance(a, dict) else str(a)
            if c and c not in codes:
                codes.append(c)
        print("[pm] 交付检查 status=%s | errors=%d | advisories=%d %s" % (
            d.get("status"), len(d.get("errors") or []), len(adv),
            ("(" + ", ".join(codes) + ")") if codes else ""))
        for e in (d.get("errors") or [])[:10]:
            print("   ERROR:", json.dumps(e, ensure_ascii=False)[:300])
    except Exception:
        print(out[-2000:])
    if rc != 0:
        die("交付检查失败，退出码 %s" % rc, rc)


def cmd_readback(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py readback <成品.pptx> [--out <md>]")
    pptx = Path(own[0]).resolve()
    info = ensure_ready()
    out_md = Path(own[own.index("--out") + 1]).resolve() if "--out" in own else pptx.with_suffix(".readback.md")
    rc, out = run_upstream(info, "scripts/source_to_md/ppt_to_md.py", [str(pptx), "-o", str(out_md)] + extra, capture=True)
    if rc != 0:
        print(out[-1500:])
        die("回读失败，退出码 %s" % rc, rc)
    text = out_md.read_text(encoding="utf-8") if out_md.exists() else ""
    slides = text.count("## Slide")
    print("[pm] 回读完成：%s（%d 页）" % (out_md, slides))
    hits = [h for h in PLACEHOLDER_HINTS if h in text]
    if hits:
        print("[pm] 警告：回读文本中发现模板占位符残留：%s" % "、".join(hits))
    else:
        print("[pm] 回读未发现模板占位符残留。")


def cmd_raw(argv):
    own, extra = split_extra(argv)
    if not own:
        die("用法：pm.py raw <上游脚本相对路径> [参数...]")
    info = ensure_ready()
    rc, _ = run_upstream(info, own[0], own[1:] + extra)
    sys.exit(rc)


def main():
    if len(sys.argv) < 2 or sys.argv[1] in ("-h", "--help", "help"):
        print(__doc__)
        return
    cmd, argv = sys.argv[1], sys.argv[2:]
    table = {
        "status": cmd_status,
        "bootstrap": lambda a: ensure_ready() and print("[pm] 运行时已就绪"),
        "import": cmd_import,
        "authoring": cmd_authoring,
        "check": cmd_check,
        "export": cmd_export,
        "deliver": cmd_deliver,
        "readback": cmd_readback,
        "raw": cmd_raw,
    }
    if cmd not in table:
        die("未知子命令：%s（可用：%s）" % (cmd, "、".join(table)))
    table[cmd](argv)


if __name__ == "__main__":
    main()
