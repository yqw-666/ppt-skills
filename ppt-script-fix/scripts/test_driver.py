"""
PPT 自动化测试驱动器（可移植版）
读取当前目录的 ppt_cases.json，生成PPT、运行结构检查、截图。

用法：
    python3 test_driver.py                   # 全量（生成+结构+截图）
    python3 test_driver.py --struct-only     # 仅结构检查（快速，不生成）
    python3 test_driver.py --case 第15讲      # 单个用例

依赖 ppt_cases.json（由 setup_cases.py 生成）。
"""
import os, sys, json, subprocess, argparse, tempfile, shutil
from pathlib import Path

SKILL_DIR   = Path(__file__).parent
OUTPUT_DIR  = Path("ppt_test_output")
SCREENSHOT_DIR = Path("ppt_screenshots")

def load_cases():
    cfg_path = Path("ppt_cases.json")
    if not cfg_path.exists():
        print("❌ 未找到 ppt_cases.json，请先运行 setup_cases.py")
        sys.exit(1)
    return json.loads(cfg_path.read_text(encoding="utf-8"))

def generate(label, prev_docx, curr_docx, script, main_t, small_t):
    OUTPUT_DIR.mkdir(exist_ok=True)
    for f in [prev_docx, curr_docx, script, main_t, small_t]:
        if not Path(f).exists():
            print(f"  ❌ 文件不存在: {f}")
            return None, None

    print(f"\n{'─'*60}\n[生成] {label}: {curr_docx}")
    r = subprocess.run(
        [sys.executable, script,
         "--prev_handout",  prev_docx,
         "--curr_handout",  curr_docx,
         "--main_template", main_t,
         "--small_template",small_t],
        cwd=str(OUTPUT_DIR), capture_output=True, text=True, timeout=180,
    )
    if r.returncode != 0:
        print(f"  ❌ 生成失败\n{r.stderr[-1500:]}")
        return None, None

    stem = Path(curr_docx).stem
    main_pptx  = OUTPUT_DIR / f"【正课】{stem}.pptx"
    small_pptx = OUTPUT_DIR / f"【小班课】{stem}.pptx"
    if not main_pptx.exists() or not small_pptx.exists():
        print("  ❌ 输出文件未找到")
        return None, None

    from pptx import Presentation
    print(f"  ✓ 正课 {len(Presentation(main_pptx).slides)}页 / 小班课 {len(Presentation(small_pptx).slides)}页")
    return str(main_pptx), str(small_pptx)

def run_structural(label, main_pptx, small_pptx):
    sys.path.insert(0, str(SKILL_DIR))
    from structural_checks import run_all_checks
    print(f"\n[结构检查] {label}")
    results = []
    if main_pptx:  results += run_all_checks(main_pptx, "main")
    if small_pptx: results += run_all_checks(small_pptx, "small")
    fails = [r for r in results if r[1] == "FAIL"]
    warns = [r for r in results if r[1] == "WARN"]
    passes= [r for r in results if r[1] == "PASS"]
    for _, _, d in fails: print(f"  ✗ FAIL  {d}")
    for _, _, d in warns: print(f"  △ WARN  {d}")
    print(f"  → {len(passes)} 通过  {len(fails)} 失败  {len(warns)} 警告")
    return fails

def run_screenshots(label, main_pptx, small_pptx):
    sys.path.insert(0, str(SKILL_DIR))
    from take_screenshots import run as screenshot
    results = {}
    safe = label.replace(" ", "_")
    for pptx, ptype in [(main_pptx, "正课"), (small_pptx, "小班课")]:
        if not pptx: continue
        out = SCREENSHOT_DIR / f"{safe}_{ptype}"
        try:
            slides = screenshot(pptx, str(out))
            results[ptype] = slides
            print(f"  {ptype}: {len(slides)} 张代表页")
        except Exception as e:
            print(f"  ✗ {ptype} 截图失败: {e}")
    return results

def print_visual_report(all_screenshots):
    print(f"\n{'═'*60}")
    print("【视觉检查报告】请依次 Read 以下截图")
    print("═"*60)
    for label, by_type in all_screenshots.items():
        for ptype, slides in by_type.items():
            print(f"\n▶ {label} · {ptype} ({len(slides)}张)")
            for num, layout, reason, png in slides:
                print(f"  第{num:02d}页 [{reason}] {layout}")
                print(f"  {png}")

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--struct-only", action="store_true")
    p.add_argument("--case", help="只跑指定 label")
    args = p.parse_args()

    cfg   = load_cases()
    cases = cfg["cases"]
    if args.case:
        cases = [c for c in cases if c["label"] == args.case]
        if not cases:
            print(f"未找到用例: {args.case}  可用: {[c['label'] for c in cfg['cases']]}")
            sys.exit(1)

    script  = cfg.get("script", "")
    main_t  = cfg.get("main_template", "")
    small_t = cfg.get("small_template", "")

    all_fails       = []
    all_screenshots = {}

    for case in cases:
        label, prev, curr = case["label"], case["prev_docx"], case["curr_docx"]

        if args.struct_only:
            # Only run structural checks on already-generated PPTs
            stem = Path(curr).stem
            main_pptx  = str(OUTPUT_DIR / f"【正课】{stem}.pptx")
            small_pptx = str(OUTPUT_DIR / f"【小班课】{stem}.pptx")
            if not Path(main_pptx).exists():
                print(f"[{label}] 尚未生成，跳过结构检查（先运行不加 --struct-only）")
                continue
        else:
            main_pptx, small_pptx = generate(label, prev, curr, script, main_t, small_t)

        fails = run_structural(label, main_pptx, small_pptx)
        all_fails.extend(fails)

        if not args.struct_only:
            shots = run_screenshots(label, main_pptx, small_pptx)
            all_screenshots[label] = shots

    print(f"\n{'═'*60}")
    print(f"总结: {len(cases)} 用例  结构失败 {len(all_fails)} 项")
    if all_fails:
        print("需修复：")
        for rule, _, detail in all_fails:
            print(f"  ✗ {rule}: {detail}")

    if all_screenshots:
        print_visual_report(all_screenshots)

    sys.exit(1 if all_fails else 0)

if __name__ == "__main__":
    main()
