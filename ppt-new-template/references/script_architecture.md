# PPT 生成脚本架构规范

生成新脚本时严格遵循此架构。

## 类结构

```
PPTGenerator（基类）
├── 通用工具方法（字体、公式、图片、表格）
├── 通用段落处理
└── generate()（由子类覆写）

MainClassPPTGenerator(PPTGenerator)   ← 正课 PPT
└── 覆写：_add_slide, _process_xxx 系列, generate()

SmallClassPPTGenerator(PPTGenerator)  ← 小班课 PPT
└── 覆写：generate(), 小班课特有方法
```

## 基类必含方法

| 方法 | 职责 |
|---|---|
| `__init__(template, docx, output)` | 初始化模板、文档、输出路径 |
| `_build_layout_map()` | 版式名→索引字典 |
| `_add_slide(layout_name)` | 添加幻灯片，找不到版式时回退到空白 |
| `_extract_runs_with_math(para)` | 提取段落的文本和 OMML 公式 |
| `_add_content_to_textframe(tf, para)` | 将段落写入文本框 |
| `_insert_omml_to_paragraph(pptx_para, omath_elem)` | 将 OMML 公式插入段落 |
| `_normalize_omath_for_pptx(omath)` | 标准化 OMML，展开 limUpp 防 WPS 冻结 |
| `_extract_text(para)` | 提取含公式的纯文本（不用 para.text）|
| `_extract_images_from_para(para)` | 提取段落中的图片 |
| `_apply_overflow_shrink(tf, placeholder)` | 溢出时先调行距再缩字号 |
| `_get_star_level(text)` | 从文本中提取⭐数量 |
| `_set_run_lang(run)` | 设置中文字体（ea typeface="微软雅黑"）|

## 字体规则（不可省略）

```python
# 每次创建 run 后必须调用
_set_run_lang(run)

# 实现中必须显式设置 ea 字体，lang= 不够
def _set_run_lang(r):
    rpr = r._r.get_or_add_rPr()
    rpr.set('lang', 'zh-CN')
    ea = rpr.find(f'{{{A_NS}}}ea')
    if ea is None:
        ea = etree.SubElement(rpr, f'{{{A_NS}}}ea')
    ea.set('typeface', '微软雅黑')
```

## 公式规则（防 WPS 冻结）

```python
# _normalize_omath_for_pptx 中必须展开 limUpp
# limUpp 直接使用会导致 WPS 卡死，必须替换为等效结构
# oMath 文本节点不能含 U+200B（零宽空格）
```

## 溢出处理顺序

1. 默认：行距 1.4，字号 20pt
2. 内容超出：改为行距 1.2，字号 18pt
3. 仍超出：按小问拆页

## 每个 `_process_xxx` 方法的结构

```python
def _process_xueyixue(self, section_paras):
    """
    处理「学一学」章节。
    版式：学一学_一个知识点（ph[15]=模块名, ph[16]=标题, ph[17]=正文）
         学一学_两个知识点（两知识点各≤3行时使用）
    """
    # 1. 解析章节内容
    # 2. 选择版式（根据内容量决定单/双知识点版式）
    # 3. 添加幻灯片
    # 4. 写入各占位符
    # 5. 处理图片
```

## 入口

```python
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--prev_handout')
    parser.add_argument('--curr_handout')
    parser.add_argument('--main_template')
    parser.add_argument('--small_template')
    args = parser.parse_args()
    
    curr_stem = Path(args.curr_handout).stem
    MainClassPPTGenerator(args.main_template, args.curr_handout,
                          f'【正课】{curr_stem}.pptx').generate()
    SmallClassPPTGenerator(args.small_template, args.curr_handout,
                           f'【小班课】{curr_stem}.pptx',
                           prev_handout=args.prev_handout).generate()
```
