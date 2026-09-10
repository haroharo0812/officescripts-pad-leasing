# -*- coding: utf-8 -*-
"""PAD 貼り付け用テキスト(Robin)の検証。
 1) PAD 本体の文法パーサ(Microsoft.Flow.RPA.Desktop.Robin.Language.dll の LangParser)で構文検証 … RobinCheck.exe parse
 2) PAD 実機のアクション定義(各 Modules.*.Actions.dll から抽出した catalog)と、アクションID・セレクター・引数名・出力名・列挙値を突合
使い方: python validate_robin.py <robin_dir> <robincheck_exe> <catalog.txt> <meta.txt> <ids.txt>
"""
import re, sys, os, subprocess, io, json

robin_dir, exe, catalog_path, meta_path, ids_path = sys.argv[1:6]

# ---- catalog: "Module.Action.Selector | args: a b c | fixed: ..." / "Module.Action | args: ... | out: ... | (no selector)"
actions = {}      # key "Module.Action.Selector" or "Module.Action" -> set(args)
class_to_id = {}  # "Module.ClassName" -> robin id
virtual = {}      # class -> virtual module name
for line in io.open(ids_path, encoding="utf-8"):
    m = re.match(r"^(\w+)\.(\w+) \| (.*?) \| (.*)$", line.rstrip("\n"))
    if not m: continue
    mod, cls, named, others = m.groups()
    rid = cls
    mi = re.search(r"\bId=(\w+)", named)
    mn = re.search(r"\bName=(\w+)", named)
    if mi: rid = mi.group(1)
    elif mn: rid = mn.group(1)
    vm = re.search(r"VirtualModuleAttribute\(Name=(\w+)\)", others)
    class_to_id[(mod, cls)] = (vm.group(1) if vm else mod, rid)

for line in io.open(catalog_path, encoding="utf-8"):
    line = line.rstrip("\n")
    m = re.match(r"^(\w+)\.(\w+)(?:\.(\w+))? \| args: (.*?) \|", line)
    if not m: continue
    mod, cls, sel, args = m.groups()
    vmod, rid = class_to_id.get((mod, cls), (mod, cls))
    key = f"{vmod}.{rid}" + (f".{sel}" if sel else "")
    argset = set(args.split())
    om = re.search(r"\| out: (.*?) \|", line)
    if om: argset |= set(om.group(1).split())
    actions[key] = argset

# 条件アクション(IF 内で使う File.IfFile.Exists 等)は ConditionAttribute 側。catalog に IfXxxAction として載るので別名も登録
for key in list(actions.keys()):
    m = re.match(r"^(\w+)\.(If\w+?)Action\.(\w+)$", key)
    if m: actions[f"{m.group(1)}.{m.group(2)}.{m.group(3)}"] = actions[key]

# ---- enums per module: "### Module" then "ENUM Name : a,b,c"  (Actions.dll と Common/Utilities/SDK dll の両方)
enums = {}
for mp in [meta_path, os.path.join(os.path.dirname(meta_path), "robin_meta_common.txt")]:
    if not os.path.exists(mp): continue
    cur = None
    for line in io.open(mp, encoding="utf-8"):
        if line.startswith("### "):
            cur = line[4:].strip().split(".")[0]   # "WebAutomation.Common" → "WebAutomation"
            continue
        m = re.match(r"^ENUM (\w+) : (.*)$", line.strip())
        if m and cur:
            enums.setdefault(cur, {}).setdefault(m.group(1), set()).update(m.group(2).split(","))
# 仮想モジュール名(Scripting/Workstation)は System の列挙を共有
enums["Scripting"] = enums.get("System", {}); enums["Workstation"] = enums.get("System", {})
# .NET 標準の列挙(実機DLL外)は名前だけ既知として警告扱い
BCL_ENUMS = {"System.ProcessWindowStyle": {"Normal", "Hidden", "Minimized", "Maximized"}}

# ---- flow files
action_re = re.compile(r"^\s*(?:IF \()?([A-Z][A-Za-z]+)\.([A-Z][A-Za-z0-9]+)(?:\.([A-Z][A-Za-z0-9]+))?\s+(.*)$")
arg_re = re.compile(r"\b([A-Z][A-Za-z0-9]*)(:|=>)\s")
enum_re = re.compile(r"\b([A-Z][A-Za-z]+)\.([A-Z][A-Za-z]+)\.([A-Za-z0-9]+)\b")
report = []
overall_ok = True
for fn in sorted(os.listdir(robin_dir)):
    if not fn.endswith(".txt"): continue
    path = os.path.join(robin_dir, fn)
    errors = []
    warnings = []
    # 1) 文法
    p = subprocess.run([exe, "parse", path], capture_output=True, text=True, encoding="utf-8", errors="replace")
    syntax_line = (p.stdout.strip().splitlines() or ["(no output)"])[0]
    if p.returncode != 0: errors.append("SYNTAX: " + syntax_line)
    # 2) 定義突合
    text = io.open(path, encoding="utf-8").read()
    # コメント除去 /# ... #/
    text_nc = re.sub(r"/#.*?#/", "", text, flags=re.S)
    # 文字列リテラル除去 $'''...'''
    text_nc = re.sub(r"\$'''.*?'''", "''", text_nc, flags=re.S)
    checked = 0
    for raw in text_nc.splitlines():
        m = action_re.match(raw)
        if not m: continue
        mod, act, sel, rest = m.groups()
        if mod in ("Display", "File", "Folder", "Web", "WebAutomation", "Variables", "Text", "DateTime", "Logging", "Clipboard", "Scripting", "System", "Excel", "UIAutomation", "PDF", "Word", "WorkQueues", "FlowControl", "Cryptography", "Outlook", "Email", "PowerPlatform", "Workstation"):
            key = f"{mod}.{act}" + (f".{sel}" if sel else "")
            if key not in actions:
                # セレクター無し表記で存在するか
                alt = f"{mod}.{act}"
                if sel and alt in actions: errors.append(f"SELECTOR?: {key} (定義は {alt} にセレクター無し)")
                else: errors.append(f"UNKNOWN ACTION: {key}")
                continue
            checked += 1
            for name, kind in arg_re.findall(rest):
                if name not in actions[key]:
                    errors.append(f"ARG: {key} に引数 {name}{kind} は無い (定義: {' '.join(sorted(actions[key]))})")
            for emod, ename, emem in enum_re.findall(rest):
                full = f"{emod}.{ename}"
                if full in BCL_ENUMS:
                    if emem not in BCL_ENUMS[full]: errors.append(f"ENUM MEMBER(BCL): {full}.{emem}")
                    else: warnings.append(f"BCL列挙(実機DLL外・未検証): {full}.{emem}")
                elif emod in enums:
                    if ename not in enums[emod]: errors.append(f"ENUM?: {full} が {emod} モジュールに無い")
                    elif emem not in enums[emod][ename]: errors.append(f"ENUM MEMBER: {full}.{emem} (候補: {','.join(sorted(enums[emod][ename]))})")
                else:
                    warnings.append(f"列挙モジュール未収録: {full}.{emem}")
    ok = not errors
    overall_ok &= ok
    report.append({"file": fn, "syntax": syntax_line, "actions_checked": checked, "ok": ok, "errors": errors, "warnings": sorted(set(warnings))})
    print(("OK " if ok else "NG ") + fn + f"  [{syntax_line}] actions={checked}")
    for e in errors: print("     - " + e)
    for w in sorted(set(warnings)): print("     ~ " + w)
json.dump(report, io.open(os.path.join(robin_dir, "..", "verification", "robin_validation.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
sys.exit(0 if overall_ok else 1)
