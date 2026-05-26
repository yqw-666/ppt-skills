"""
扫描当前目录，自动发现讲义（.docx）和模板（.pptx），
推断讲次顺序，生成 ppt_cases.json 供 test_driver.py 使用。

用法：
    python3 setup_cases.py          # 交互模式，让用户确认
    python3 setup_cases.py --yes    # 直接写入，不询问
"""
import os, sys, re, json, glob

LECTURE_RE = re.compile(r'第(\d+)讲|点睛课?(\d+)|第(\d+)章', flags=re.UNICODE)

def _lecture_sort_key(path):
    name = os.path.basename(path)
    m = LECTURE_RE.search(name)
    if m:
        num = next(g for g in m.groups() if g is not None)
        prefix = 1000 if '点睛' in name else 0
        return prefix + int(num)
    return 9999

def find_files():
    cwd = os.getcwd()
    docx = sorted(
        [f for f in glob.glob(os.path.join(cwd, "*.docx"))
         if not os.path.basename(f).startswith("~$")],
        key=_lecture_sort_key
    )
    main_pptx  = glob.glob(os.path.join(cwd, "正课*模板*.pptx"))
    small_pptx = glob.glob(os.path.join(cwd, "小班课*模板*.pptx"))
    scripts    = glob.glob(os.path.join(cwd, "generate_ppt_v*.py"))
    return docx, main_pptx, small_pptx, scripts

def build_cases(docx_files):
    cases = []
    for i in range(1, len(docx_files)):
        prev = os.path.basename(docx_files[i-1])
        curr = os.path.basename(docx_files[i])
        label_m = LECTURE_RE.search(curr)
        label = f"第{label_m.group(0)}" if label_m else os.path.splitext(curr)[0][:10]
        cases.append({"label": label, "prev_docx": prev, "curr_docx": curr})
    return cases

def main():
    auto = "--yes" in sys.argv
    docx, main_t, small_t, scripts = find_files()

    print(f"\n扫描结果（当前目录: {os.getcwd()}）")
    print(f"  讲义文件 ({len(docx)}): " + ", ".join(os.path.basename(d) for d in docx))
    print(f"  正课模板: {[os.path.basename(t) for t in main_t]}")
    print(f"  小班课模板: {[os.path.basename(t) for t in small_t]}")
    print(f"  生成脚本: {[os.path.basename(s) for s in scripts]}")

    if not docx:
        print("❌ 未找到 .docx 文件，请在包含讲义的目录中运行")
        sys.exit(1)
    if not main_t:
        print("⚠  未找到正课模板（文件名含"正课"和"模板"）")
    if not small_t:
        print("⚠  未找到小班课模板（文件名含"小班课"和"模板"）")
    if not scripts:
        print("⚠  未找到生成脚本（generate_ppt_v*.py）")

    cases = build_cases(docx)
    print(f"\n推断的测试用例（{len(cases)} 个）：")
    for c in cases:
        print(f"  [{c['label']}]  prev={c['prev_docx']}  curr={c['curr_docx']}")

    if not auto:
        ans = input("\n确认写入 ppt_cases.json？(y/n) ").strip().lower()
        if ans != 'y':
            print("已取消")
            sys.exit(0)

    config = {
        "main_template":  os.path.basename(main_t[0])  if main_t  else "",
        "small_template": os.path.basename(small_t[0]) if small_t else "",
        "script":         os.path.basename(scripts[0]) if scripts else "",
        "cases": cases
    }
    with open("ppt_cases.json", "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)
    print("✓ 已写入 ppt_cases.json")
    print("  如需修改用例顺序或增删用例，直接编辑此文件")

if __name__ == "__main__":
    main()
