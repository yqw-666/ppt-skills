# ppt-skills

Claude Code Skills for PPT课件生成。

## 包含的 Skills

### ppt-new-template
新PPT模板到来时使用。解析模板版式结构、建立讲义章节映射、生成生成脚本。

### ppt-script-fix
验证和修复PPT课件生成脚本。自动化测试循环：结构检查 + 生成测试 + 截图 + 视觉诊断。

## 安装

```bash
npx skills add yqw-666/ppt-skills
```

## 触发条件

- `ppt-new-template`：说"新模板来了"、"换模板了"、"生成新脚本"
- `ppt-script-fix`：说"PPT有问题"、"修改脚本"、"跑测试"、"验证效果"
