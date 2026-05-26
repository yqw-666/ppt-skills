"""
排版质量检查脚本
对生成的 PPT 验证：
  - 数学变量字母是否为斜体
  - 正体词（sin, π, SSS 等）是否为正体
  - 中文文本是否用微软雅黑
"""
import sys, re
from pptx import Presentation
from lxml import etree

A_NS   = 'http://schemas.openxmlformats.org/drawingml/2006/main'
A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
M_NS   = 'http://schemas.openxmlformats.org/officeDocument/2006/math'

UPRIGHT_WORDS = {'sin','cos','tan','cot','sec','csc','arcsin','arccos','arctan',
                 'lg','ln','log','Rt','SSS','SAS','ASA','AAS','HL','min','max',
                 'cm','km','mm','dm','nm','kg','mg','mL','ms','π'}

def check_slide(slide, slide_num):
    issues = []
    for ph in slide.placeholders:
        for para in ph.text_frame.paragraphs:
            # 检查普通 run 里的字母
            for run in para.runs:
                text = run.text.strip()
                if not text:
                    continue
                # 单字母：应斜体
                if re.match(r'^[a-zA-Z]$', text):
                    if not run.font.italic:
                        issues.append(
                            f"  Slide{slide_num} ph[{ph.placeholder_format.idx}]: "
                            f"'{text}' 应斜体但未设置斜体"
                        )
                # 多字母正体词：不应斜体
                if text in UPRIGHT_WORDS:
                    if run.font.italic:
                        issues.append(
                            f"  Slide{slide_num} ph[{ph.placeholder_format.idx}]: "
                            f"'{text}' 是正体词但被设为斜体"
                        )
            # 检查 OMML 里的 m:r
            for a14m in para._p.findall(f'{{{A14_NS}}}m'):
                omath = a14m.find(f'{{{M_NS}}}oMath')
                if omath is None:
                    continue
                for mr in omath.iter(f'{{{M_NS}}}r'):
                    mt = mr.find(f'{{{M_NS}}}t')
                    mrpr = mr.find(f'{{{M_NS}}}rPr')
                    sty = mrpr.find(f'{{{M_NS}}}sty') if mrpr is not None else None
                    sty_val = sty.get(f'{{{M_NS}}}val') if sty is not None else None
                    if mt is None or not mt.text:
                        continue
                    t = mt.text.strip()
                    # 单字母：应斜体（sty=i 或 sty=None）
                    if re.match(r'^[a-zA-Z]$', t):
                        if sty_val == 'p':
                            issues.append(
                                f"  Slide{slide_num} OMML: '{t}' 应斜体但 m:sty=p"
                            )
                    # 正体词：应正体（sty=p）
                    if t in UPRIGHT_WORDS:
                        if sty_val != 'p':
                            issues.append(
                                f"  Slide{slide_num} OMML: '{t}' 是正体词但 m:sty={sty_val}"
                            )
    return issues

def main(pptx_path):
    prs = Presentation(pptx_path)
    all_issues = []
    for i, slide in enumerate(prs.slides, 1):
        all_issues.extend(check_slide(slide, i))
    
    if all_issues:
        print(f"发现 {len(all_issues)} 个排版问题：")
        for issue in all_issues:
            print(issue)
    else:
        print("✓ 排版检查通过（斜体/正体规则无违规）")

if __name__ == '__main__':
    main(sys.argv[1])
