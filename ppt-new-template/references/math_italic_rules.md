# 数学字符正/斜体规则（通用）

本文档描述两套规则：
1. **Word OMML 处理规则**（v4 旧脚本，处理来自 Word 的 m:oMath）
2. **纯文本转 OMML 规则**（v5 新脚本，处理无 OMML 的讲义）

---

## 一、Word OMML 处理规则（v4 脚本适用）

### 适用场景
Word 讲义里包含真正的数学公式对象（`m:oMath` 元素数量 > 0）时使用。

### 规则优先级（从高到低）

| 优先级 | 规则 | 说明 |
|--------|------|------|
| 1 | **正体强制词**（`_UPRIGHT_EXACT_RE`）| `sin cos tan cot sec csc arcsin arccos arctan lg ln log Rt min max SSS SAS ASA AAS HL cm km mm dm nm kg mg mL ms π` → 强制正体，**覆盖** Word 显式斜体 |
| 2 | **Word 显式斜体** (`w:i`)| 读取 `w:rPr/w:i`：存在且不为 `0/false/off` → 斜体；存在且为 `0/false/off` → 正体 |
| 3 | **多 run 滑动窗口**（`_mark_multi_run_upright`）| 将 1~6 个相邻 run 的文本拼合，若匹配 `_UPRIGHT_SYMBOLS` 则整窗口标正体。最长匹配优先 |
| 4 | **含拉丁字母的纯拉丁文本**| 无显式 `w:i`、无中文字符、含 `[a-zA-Z]` → 默认斜体（数学变量惯例） |
| 5 | **含拉丁+中文的混合文本**| 无显式 `w:i`、含中文字符、含 `[a-zA-Z]` → 不强制斜体（拉丁字母是标注而非变量） |

### 正体符号完整列表

```python
# 单 run 完整匹配（_UPRIGHT_EXACT_RE）
sin cos tan cot sec csc
arcsin arccos arctan
lg ln log
Rt min max
SSS SAS ASA AAS HL
cm km mm dm nm
kg mg mL ms
π

# 多 run 滑动窗口（_UPRIGHT_SYMBOLS，含上述所有 + 不可单独匹配的缩写）
```

### 实现要点

```python
# PPT 侧 m:r 写法：
# 正体 → m:sty val="p" + a:rPr i="0"（不写 i 或 i="0"）
# 斜体 → m:sty val="i"（或省略）+ a:rPr i="1"

# a:rPr 必须含显式 sz（避免 WPS 无限递归）
# a:rPr 必须含 lang="en-US"，不含 a:ea（ea + zh-CN 会触发 WPS 中文字体测量问题）
```

---

## 二、纯文本转 OMML 规则（v5 新脚本适用）

### 适用场景
Word 讲义里无 `m:oMath` 元素（全部数学以 Unicode 纯文字书写），需要从文本检测并生成 OMML。

### Step 1：检测数学段落（`_split_math_text`）

**触发条件**：文本含 `× ÷ = ≠ ≤ ≥ ± √ ∞ ∑ ∏` 中的任意字符。

**分割算法**：
1. 按中文字符（CJK）和中文标点进行边界分割
2. 非中文片段 → 若含上述触发字符 → 视为数学段；否则 → 普通文本

**边界字符集**（遇到即终止数学段）：
```
中文字符 [一-鿿] + 中文标点 ，。；：！？（）【】「」""''、…—
```

**示例**：
```
"算式 1 × 2 × 3 × · · · × 50 的计算结果的末尾有多少个连续的0？"
→ [('text','算式 '), ('math','1 × 2 × 3 × · · · × 50'), ('text',' 的计算结果…')]

"自然数 A 分解质因数是 A = a × a × a × b × b × c ，a、b、c 是不同的质数"
→ [('text','自然数 A 分解质因数是 '), ('math','A = a × a × a × b × b × c'), ('text',' ，a、b、c…')]
```

### Step 2：词元化数学表达式（`_tokenize_math_expr`）

| 词元类型 | 检测规则 | 样式 |
|---------|---------|------|
| **单字符常量** | `π`（`_UPRIGHT_SINGLE` 集合，不检查词边界）| **正体** |
| **正体词**（函数/单位/几何符号） | 贪婪匹配 `_UPRIGHT_WORDS`，下一字符不为 ASCII 字母 | **正体** |
| **单字母变量** | 单个 `[a-zA-Z]`，不属于任何正体词 | *斜体* |
| **数字** | `[0-9]+`（可含小数点） | 正体 |
| **运算符/空格** | `× ÷ = ≠ ≤ ≥ ± + - * / ^ _ ( ) [ ] . · … ` 及空格 | 正体 |

**完整正体词集**：

```
三角函数：sin cos tan cot sec csc arcsin arccos arctan
对数函数：lg ln log
几何符号：Rt SSS SAS ASA AAS HL
最值函数：min max
长度单位：cm km mm dm nm
质量单位：kg mg
体积/时间：mL ms
单字符常量：π
```

**词边界规则（关键）**：
- 正体词后的下一字符须满足"不是 ASCII 字母"才匹配
- 中文字符（如`全等`中的`全`）在 Python 3 `.isalpha()` 返回 `True`，但不是 ASCII → **正确地视为词边界**
- 因此 `SSS全等` 可以正确识别为 `p:SSS` + `i:全等`
- `π` 使用 `_UPRIGHT_SINGLE` 单独处理，**不受词边界限制**（`πr²` 中 π 前后是变量字母也能正确识别）

**已知限制**：
- `sinx`（无空格）→ 无法识别，整体当变量处理；推荐使用 `sin x` 或 `sin(x)`
- 单字母单位 `s`（秒）、`m`（米）等与变量同形，无法自动区分，需手动处理

### Step 3：生成 OMML（`_build_omath_from_plain`）

每个词元生成一个 `m:r` 元素：

```xml
<m:r>
  <m:rPr>
    <m:sty m:val="i"/>  <!-- 斜体变量 -->
    <!-- 或 -->
    <m:sty m:val="p"/>  <!-- 正体（数字、运算符、函数名） -->
  </m:rPr>
  <a:rPr lang="en-US" altLang="zh-CN" sz="2000" b="0" i="1|0" smtClean="0">
    <a:latin typeface="Times New Roman"/>
  </a:rPr>
  <m:t xml:space="preserve">text</m:t>
</m:r>
```

**关键约束**：
- `a:rPr` 的 `i` 值与 `m:sty` 保持一致（变量 `i="1"`，其余 `i="0"`）
- 不使用 `a:ea`（会触发 WPS CJK 字体测量 bug）
- `m:t` 设置 `xml:space="preserve"` 保留空格
- 相邻同类词元合并为一个 `m:r`

---

## 三、两套规则的统一要点

无论来自 Word OMML 还是纯文本生成：

| 场景 | 处理方式 |
|------|---------|
| `sin`、`cos`、`log` 等函数名 | 正体（`m:sty val="p"`） |
| `cm`、`kg` 等单位 | 正体 |
| 单字母变量 `a`、`b`、`x`、`N` | 斜体（`m:sty val="i"`） |
| 数字 `1`、`50`、`3492` | 正体 |
| 运算符 `×`、`=`、`+` | 正体 |
| 与中文混合的字母（如"三年级A+"） | 不转 OMML，作为中文文本的一部分 |
