# Word 与 GitHub 自动化协作规则

> 仅在目标仓库需要完成“DOCX 直接进 GitHub → Windows self-hosted runner → Microsoft Word 原生渲染 PDF → 版式 QA”闭环时读取。  
> 普通 Word 排版只读 `DOCUMENT_FORMATTING.md`；普通 Git 操作只读 `GIT_OPERATIONS.md`。

## 一、先理解这套方法

核心职责只有三层：

```text
AI / ChatGPT
修改 DOCX，并把 DOCX 二进制提交 GitHub
        ↓
GitHub
保存版本、触发 Actions、保留 PDF / QA 结果
        ↓
Windows self-hosted runner
调用真实 Microsoft Word：DOCX → PDF → QA
```

用户电脑只是 Word 的真实执行环境，不需要 AI 通过鼠标键盘远程控制。

只有在目标仓库已经能够使用对应 Windows self-hosted runner 时，才执行后续自动化；否则只完成当前可验证的环节，并明确说明未渲染。

## 实现模板

实际 workflow 与 PowerShell 脚本统一以 `office-renderer/word-automation-Template` 为实现模板。该仓库只提供自动化方法，不作为业务 Word 文档的中转仓库。

目标项目中的 Word 文件保持原有目录结构：

```text
任意目录/文件.docx
→ Windows self-hosted runner
→ Microsoft Word
→ 任意目录/文件.pdf
```

要求：

- 不要求把 DOCX 移到固定的 `docs/` 目录；
- PDF 与对应 DOCX 同目录、同文件名，仅扩展名不同；
- workflow 应扫描目标仓库中受 Git 管理的 `.docx`，而不是扫描模板仓库中的业务文件；
- 新项目可从该模板建立；已有项目同步必要 workflow / scripts 即可；
- 组织级 runner 按标签选择，不绑定具体电脑；多台合格机器在线时由 GitHub 选择可用 runner。

## 二、标准闭环

```text
读取项目规则和目标文件
→ 按 GIT_OPERATIONS.md 确定目标分支，以及是否需要临时分支或 PR
→ 修改 DOCX
→ DOCX 二进制直接提交 GitHub
→ GitHub Actions 调用 Windows runner
→ Microsoft Word 原生导出 PDF
→ 结构化 QA
→ 获取 PDF 做视觉 QA
→ 有问题：继续修改并重新渲染
→ 无问题：按当前任务要求完成或交用户审核
```

分支、提交、PR、合并和历史保护统一遵守 `GIT_OPERATIONS.md`，本文件不重复定义。

## 三、DOCX 直接写入 GitHub

`.docx` 是二进制文件，不得按 UTF-8 文本写入。

当 GitHub 工具支持 Git Data 时，优先使用：

```text
DOCX 原始字节
→ Base64
→ create_blob（encoding=base64）
→ create_tree
→ create_commit
→ update_ref（force=false）
```

要求：

- 必须使用真实 DOCX 原始字节；
- 新版本原则上覆盖同一路径，依靠 Git 历史保留版本；
- 不无意义创建 `v2`、`final`、`最终版2` 等重复文件；
- 不强制更新分支引用；
- 提交后验证目标 DOCX 已进入预期分支和提交；
- 遇到文件大小或接口限制时明确报告，不擅自改用其他存储方式。

普通 `create_file` / `update_file` 文本接口不作为 DOCX 二进制写入方案。

## 四、Word 原生渲染

当目标仓库可使用 Windows self-hosted runner 时：

```text
GitHub DOCX
→ Windows self-hosted runner
→ Microsoft Word
→ ExportAsFixedFormat
→ PDF
```

正式版式以该轮 Microsoft Word 生成的 PDF 为准。除非用户明确接受差异，不把 LibreOffice、Pandoc 等其他排版引擎生成的 PDF 当作正式版式依据。

渲染前确认 runner、Word、字体/模板和目标提交；渲染后确认 PDF 实际生成、非空且与当前 DOCX 对应。

## 五、版式 QA

QA 分两层：

1. **结构化 QA**：用 Word COM / 文档结构检查机器可稳定判断的问题，例如空白页、表格超宽、浮动对象越界、异常小字号、短尾行等。
2. **PDF 视觉 QA**：实际查看本轮 Word 生成的 PDF，检查标题、分页、缩进、表格、图片、页眉页脚、横纵页面及整体可读性。

具体文档格式要求继续遵守 `DOCUMENT_FORMATTING.md`，本文件不重复列举全部排版规则。

没有实际获取并检查本轮 PDF 时，不得声称“版式正常”或“全文版式已检查”。

## 六、迭代与完成

发现问题后必须重新走完整链路：

```text
修改 DOCX
→ 重新提交
→ Word 重新渲染
→ 重新 QA
```

不得修改 DOCX 后继续沿用旧 PDF。

只有相关环节实际完成后，才能声称本轮自动化处理完成。如果本任务通过 PR 供用户审核，自动渲染成功或 QA 通过都不等于用户已经批准合并。

## 七、异常处理

- **Runner Offline：** 保留 DOCX 提交，说明尚未渲染。
- **Word 渲染失败：** 保留 DOCX 和日志，不把错误 PDF 当正式结果。
- **字体/模板环境不一致：** 当前 PDF 不作为权威版式。
- **QA 失败：** 保留问题结果，继续修改。
- **GitHub 二进制写入失败：** 说明真实限制，不擅自换存储方案。
- **链路只完成一部分：** 明确区分已完成和未验证环节。

## 八、组织级 runner

如果 self-hosted runner 注册在 GitHub Organization 级别，可按组织权限供该组织内多个仓库复用。每个仓库仍需有自己的触发 workflow 或其他调用方式；组织级 runner 只提供执行能力，不会自动让所有仓库具备 Word 渲染流程。
