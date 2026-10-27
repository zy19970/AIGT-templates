# Word 与 GitHub 自动化协作规则

> 仅在当前任务涉及 DOCX 二进制提交 GitHub，或需要完成“DOCX 进入 GitHub → AI 需要格式检查时手动触发 → Windows self-hosted runner → Microsoft Word 原生渲染 PDF → PDF 回写 → 最终版式检查”闭环时读取。  
> 本文件只定义 Office 二进制进入 GitHub 后的自动化处理链路；项目 Office 日常承载、GitHub/网盘职责和同步规则见 `OFFICE_CLOUD_SYNC.md`，其他直接相关专项规则按 `AGENTS.md` 路由读取。

## 一、先理解这套方法

本文件是一条按需调用的 GitHub + Microsoft Word 自动化工具链。是否将当前 Office 文件提交 GitHub，由项目规则及 `OFFICE_CLOUD_SYNC.md` 决定；本文件只负责 DOCX 按需进入 GitHub 后的二进制提交、Word 原生渲染、PDF 回写与 QA，Office 工作文件的日常保存位置仍由项目规则及 `OFFICE_CLOUD_SYNC.md` 决定。

核心职责分为四层：

```text
本次选定的 Word Skill
完成 DOCX 排版、校验或修复
        ↓
按项目规则保存当前 Office 工作文件
采用网盘/云盘协作时，更新原网盘/云盘位置
        ↓
当前任务是否按项目规则或用户要求，需要将 DOCX 提交到 GitHub？
（包括：明确要求入库，或为了执行 Word 原生版式 QA 而需要提供 GitHub 中的 DOCX）
        ↓
不需要
→ 按项目规则保存 Office 工作文件；不提交 GitHub，本自动化链路结束

需要
→ AI / ChatGPT 将 DOCX 按需提交 GitHub
        ↓
当前任务是否需要真实 Word 渲染 / PDF 版式 QA？
        ↓
不需要
→ 核验 DOCX 提交结果；不触发 Runner，本自动化链路结束

需要
→ AI / ChatGPT 手动触发 workflow_dispatch
        ↓
Windows self-hosted runner
原生 Git 同步 → Microsoft Word → 同目录 PDF → PDF 回写仓库
        ↓
GitHub-hosted runner / AI
按需获取最新 PDF → 实际查看 PDF 做最终视觉检查
```

Windows self-hosted runner 只承担必须依赖本机 Windows、Microsoft Word、字体或模板环境的工作。能在 GitHub-hosted runner 或 AI 当前环境完成的打包、下载、文本分析等工作，不无必要占用 Windows Word Runner。

**DOCX 提交与 PDF 渲染默认解耦。** 普通新增、修改或推送 `.docx` 不应自动触发 Word→PDF workflow；PDF 渲染是 AI 为执行格式、版式或最终视觉 QA 而按需调用的检查步骤，默认通过 `workflow_dispatch` 显式触发。

用户电脑只是 Word 的真实执行环境，不需要 AI 通过鼠标键盘远程控制。

只有在目标仓库已经能够使用对应 Windows self-hosted runner 时，才执行后续自动化；否则只完成当前可验证的环节，并明确说明尚未完成 Word 原生渲染。

## 二、实现模板

实际 workflow 与 PowerShell 脚本统一以 `office-renderer/word-automation-Template` 当前版本为实现模板。该仓库只提供自动化方法，不作为业务 Word 文档的中转仓库。

采用模板前应以模板仓库当前实际文件为准，不根据历史对话重新手写旧版本 workflow。

目标项目中的 Word 文件保持原有目录结构：

```text
任意目录/文件.docx
→ Windows self-hosted runner
→ Microsoft Word
→ 任意目录/文件.pdf
```

要求：

1. 不要求把 DOCX 移到固定的 `docs/` 目录。
2. PDF 与对应 DOCX 同目录、同文件名，仅扩展名不同。
3. workflow 扫描目标仓库中受 Git 管理的 `.docx`，而不是把业务文件复制到模板仓库。
4. 新项目可从模板建立；已有项目只同步必要 workflow / scripts。
5. 组织级 runner 按标签选择，不绑定具体电脑；多台合格机器在线时由 GitHub 选择可用 runner。
6. Word→PDF workflow 默认只使用 `workflow_dispatch` 按需手动触发，不监听普通 DOCX `push`。

## 三、标准闭环：需要版式检查时再生成 PDF

默认流程为：

```text
读取项目规则和目标文件
→ 按 GIT_OPERATIONS.md 确定目标分支；只有用户明确要求 PR 时才进入 PR 流程
→ 如果项目 Office 日常位于网盘/云盘，先取得当前最新 DOCX
→ 使用本次选定的 Word Skill 完成本轮 DOCX 处理或确认
→ 分开判断两个问题：① 是否按项目规则或用户要求需要将 DOCX 提交 GitHub；② 是否需要 Word 原生渲染和 PDF 版式 QA
→ DOCX 不需要进入 GitHub（也不需要通过 GitHub Runner 做 QA）：按项目规则保存 Office 工作文件，本自动化链路结束
→ DOCX 需要进入 GitHub：按需提交本轮 DOCX 二进制，并核验提交结果
→ 如果不需要 Word 原生渲染 / PDF 版式 QA：不触发 Runner，按当前任务要求完成或交用户审核
→ 如果需要 Word 原生渲染 / PDF 版式 QA：AI 手动触发 workflow_dispatch
→ Windows self-hosted runner 使用原生 Git 同步目标提交
→ Microsoft Word 原生导出 PDF
→ 确认 PDF 已生成、非空且与当前 DOCX 对应
→ PDF 直接提交回 DOCX 原目录
→ 获取本轮最新 PDF
→ 对需要验收的正式材料实际做 PDF 视觉检查
→ 有问题：返回本次选定的 Word Skill 修正 DOCX；如仍需 Word 原生版式复核，再将修正版 DOCX 按需提交 GitHub 并重新触发渲染检查
→ 无问题：按当前任务要求完成或交用户审核
```

**PDF 是格式检查的输入，不是“格式检查完成后”才生成的产物。** 需要依赖 Microsoft Word 真实版式判断时，应先手动生成本轮 PDF，再由 AI 实际查看并完成视觉 QA。

**不要把耗时、误报较多的 Word 原生版式诊断默认放在 PDF 回写之前。** PDF 成功生成后，应优先让本轮 Word 渲染结果进入仓库，使其成为后续检查的明确依据。

分支、提交、PR、合并和历史保护统一遵守 `GIT_OPERATIONS.md`，本文件不重复定义。

## 四、Windows self-hosted runner 的默认约束

### 1. self-hosted Word job 默认不下载外部 Action

Windows Word Runner 的核心 job 应尽量做到 **零 `uses:`**。

默认不要在该 job 中使用：

```yaml
uses: actions/checkout@v5
uses: actions/upload-artifact@v4
```

原因是外部 Action 会在 job 初始化阶段下载；当 self-hosted Runner 访问 `codeload.github.com` 较慢或不稳定时，可能在 Word 尚未启动之前就消耗大量时间甚至失败。

推荐使用：

```text
原生 git fetch / checkout
→ Word 原生渲染
→ git commit / push PDF
```

需要 artifact 时，优先由 `ubuntu-latest` 等 GitHub-hosted runner 在后续 job 中执行 `actions/checkout` 和 `actions/upload-artifact`。

网络代理可作为诊断或应急手段，但默认方案应优先从架构上消除 Windows Word Runner 对外部 Action 下载的依赖，而不是把主链路绑定到固定代理。

### 2. self-hosted 工作区是持久的，不把旧远程跟踪引用当权威状态

self-hosted Runner 可能长期复用同一工作目录，因此本地 `origin/<branch>` 可能陈旧或与远端历史出现分叉。

提交 PDF 前需要判断目标分支是否在渲染期间前进时，优先直接读取远端真实 SHA，例如：

```text
git ls-remote origin refs/heads/<branch>
```

再与本轮 `HEAD` 比较。

不要为了获得远端 SHA 而机械地用浅 `fetch` 强制更新长期存在的 `origin/<branch>` 本地引用；这可能因 non-fast-forward 产生与业务文件无关的失败。

### 3. 防止旧任务回写覆盖新版本

同一分支的 Word 渲染 workflow 默认应考虑：

```yaml
concurrency:
  group: word-render-${{ github.ref }}
  cancel-in-progress: true
```

渲染开始时记录本轮源提交 SHA，以及影响本轮结果的输入标识，包括目标 DOCX、实际使用的模板/样式、workflow/脚本和渲染配置；同时记录目标 PDF 路径当时的 blob SHA（若不存在则记录不存在）。提交 PDF 前再次读取远端分支 SHA。

如果分支已前进，不得仅因 HEAD 不同就一律判定渲染结果过期，也不得把旧提交强推回去。应比较源提交与最新分支之间的实际变更，并核对渲染输入是否变化：

1. 任何影响本轮渲染结果的输入发生变化，必须基于最新输入重新渲染。
2. 仅无关文件变化时，只有在确认渲染输入未变、目标 PDF 路径未被并发修改后，才可将本轮 PDF 作为单独变更提交到最新分支；新提交必须以最新 HEAD 为父提交，并使用非强制更新及等效并发保护。
3. 目标 PDF 路径发生变化、输入变化无法判定，或提交时出现新的并发更新时，不得直接覆盖；应重新核对并协调，必要时重新渲染。

不得使用 force push 解决这类问题。

### 4. workflow 内的 GITHUB_TOKEN 推送不会可靠地递归触发下一条 workflow

不要设计成：

```text
workflow A 用 GITHUB_TOKEN 推送 DOCX/PDF
→ 假设这次 push 自动触发 workflow B
```

如果后续动作是当前闭环的一部分，应优先放在同一个 workflow 的后续 job 中；确需单独触发时，使用明确的 `workflow_dispatch`、外部授权调用或其他显式调度机制。

不要依赖 `GITHUB_TOKEN` push 的递归触发行为完成关键链路。

## 五、DOCX 二进制提交 GitHub

`.docx` 是二进制 ZIP/OOXML 文件，不得按 UTF-8 文本写入。本节的 Git Data 标准路径适用于 AI/ChatGPT 通过远程 GitHub 连接器/API 直接写入 DOCX 原始字节的场景；该场景支持 Git Data 时，优先直接写入，不通过临时 workflow、临时 Base64 文件或云盘中转搬运 DOCX。

如果 DOCX 已位于本地开发工作区或 Runner 工作区，应按 `GIT_OPERATIONS.md` 及本文件第四节使用对应的原生 Git 工作流，不得仅为统一接口而将本地文件重新经远程 API 写入。无论采用哪种方式，都要核对目标分支最新 HEAD、实际变更范围和最终目标路径；更新远端时使用非强制覆盖方式，并在发现并发更新时重新读取和协调差异。

标准路径：

```text
DOCX 原始字节
→ 可选：记录文件大小和 SHA256
→ Base64（仅作为 create_blob 的 API 传输编码）
→ create_blob（encoding=base64）
→ create_tree（基于目标分支当前 tree，将目标路径指向新 blob）
→ create_commit（parent 为目标分支当前 HEAD）
→ update_ref（force=false）
→ 重新读取目标路径并验证提交结果
```

要求：

1. `Base64` 只用于 `create_blob` 的传输参数，不把 Base64、gzip 分片或其他二进制载荷保存成临时仓库文件再由 workflow 解码。
2. 普通 `create_file` / `update_file` 是 UTF-8 文本接口，不用于 `.docx`、`.xlsx`、`.pptx`、`.pdf` 等二进制文件。
3. 创建 tree 和 commit 前以目标分支最新 HEAD 为基线；`update_ref` 使用 `force=false`。如果分支已前进，应重新读取最新状态，不用 force push 覆盖。
4. 新版本原则上覆盖原路径，依靠 Git 历史保留版本，不无意义创建 `v2`、`final`、`最终版2` 等重复文件。
5. API 调用成功不等于文件已正确进入仓库。提交后至少确认目标路径存在于预期分支和新 commit，且 blob 已更新；环境允许时再核对文件大小或哈希。
6. 不把 workflow 已启动、临时文件已生成或中间载荷已上传当作 DOCX 推送完成的依据。
7. 在远程连接器/API 直写场景中，如果当前 GitHub 工具不支持 Git Data、文件超过当前连接器实际可处理范围，或直接二进制写入失败，应如实说明限制。项目已有网盘/云盘 Office 工作文件时，继续以该文件作为当前 Office 工作版本；本链路如果明确要求 GitHub 中存在 DOCX 才能继续，则在无法可靠提交时如实说明该自动化环节尚未完成，不为绕过限制额外制造重复副本或复杂中转链路。

二进制传输完整与 Word 文档结构有效是两件事。正式 DOCX 不应把“直接解包并整体重写 OOXML”作为默认编辑方法；低层 OOXML 修改如果改变包内 XML、关系或序列化结果，必须进行相应完整性验证，涉及正式版式或兼容性时再通过 Microsoft Word 原生重新打开验证。Word 提示文件损坏、需要修复或无法正常打开时，不得把问题简单归因于 GitHub 推送。


## 六、Word 原生渲染与 PDF 回写

当 AI 需要使用真实 Microsoft Word 版式进行格式检查，且目标仓库可使用 Windows self-hosted runner 时，手动触发：

```text
GitHub DOCX
→ workflow_dispatch
→ Windows self-hosted runner
→ Microsoft Word
→ ExportAsFixedFormat
→ PDF
→ 与 DOCX 同目录回写 GitHub
```

正式版式以该轮 Microsoft Word 生成的 PDF 为准。除非用户明确接受差异，不把 LibreOffice、Pandoc 等其他排版引擎生成的 PDF 当作正式版式依据。

渲染后至少确认：

1. Word 能正常打开目标 DOCX。
2. PDF 实际生成且文件非空。
3. PDF 路径与对应 DOCX 一一匹配。
4. 提交 PDF 前核对目标分支当前状态；若渲染期间分支前进，按第四节第 3 款比较实际变更、渲染输入和目标 PDF 路径，不得仅凭分支 SHA 不同就判定结果过期。
5. PDF 实际推送到了预期分支，而不是仅存在于 Runner 临时目录。

如果 Word 原生导出成功但 PDF 推送失败，应把问题区分为 Git/网络问题，不得误报成文档格式失败。

## 七、版式 QA 的正确分工

Word Skill 负责模板规则、DOCX 内部结构与格式校验；本文件中的 Word 原生版式诊断只检查依赖 Microsoft Word 实际分页和对象布局后才能可靠判断的问题，不替代 Word Skill 校验。

在进入最终视觉检查阶段后，PDF 视觉 QA 与 Word 原生版式诊断的分工如下。

### 1. PDF 视觉 QA：最终验收依据

对本轮 Word 生成并已回写的 PDF 实际查看，检查：

1. 页面是否完整，有无异常空白页。
2. 标题、正文、缩进、行距是否明显异常。
3. 表格是否溢出、遮挡、过度压缩或跨页异常。
4. 图片、浮动对象、页眉页脚是否错位。
5. 横纵页面是否合理。
6. 是否存在明显难读或与模板不一致的版面。

用户要求“最终格式检查”时，应优先检查真正需要提交或验收的正式材料。除非用户要求全仓库检查，不要把空白模板、历史背景资料、通知原件等无关 DOCX 全部纳入耗时的最终视觉验收。

没有实际获取并检查本轮 PDF 时，不得声称“版式正常”“全文格式已检查”或“没有排版问题”。

### 2. Word 原生版式诊断：按需辅助，不默认阻塞 PDF

Word COM / 原生版式诊断脚本可用于检查必须依赖 Microsoft Word 实际分页或对象布局才能较稳定判断的问题，但默认不对全仓库全部 DOCX 执行逐段、逐行的重型扫描，也不承担模板规则、字体样式或 OOXML 结构校验职责。

Word 原生版式诊断适合：

1. 用户明确要求机器化全文排查某类问题。
2. 已经发现某一类可稳定复现的问题，需要定向扩大检查。
3. 检查明确的硬错误，例如 Word 无法打开、PDF 无法生成、输出为空，或经过验证可靠的表格/对象越界规则。

类似“短尾行”“疑似分页不美观”等启发式规则容易产生大量假阳性，不应默认作为整个 workflow 的 FAIL 条件，更不应因此阻止已经正确生成的 PDF 回写仓库。

如果 Word 原生版式诊断本身耗时明显高于 Word 渲染，应重新评估检查范围和规则可靠性，而不是机械增加 timeout。

## 八、artifact 与仓库 PDF 的关系

对于 Office 日常直接保存在 GitHub 的项目，仓库中与 DOCX 同目录的最新 PDF 是本轮 Word 渲染结果的主要版本化载体。对于使用网盘/云盘承载 Office 工作文件的项目，该 PDF 是本轮 Word 原生渲染和版式 QA 的版本化检查产物，不取代网盘/云盘中的当前 Office 工作文件。

artifact 的主要用途是：

```text
集中下载若干正式 PDF
→ 供 AI / 人工视觉检查
```

artifact 不应成为 PDF 回写仓库的前置条件，也不应因为 `upload-artifact` 下载或网络失败而阻止有效 PDF 进入仓库。

如果需要 artifact，优先由 GitHub-hosted runner 在 PDF 回写成功后打包。

## 九、迭代与完成

发现问题后，如需继续依赖真实 Word 版式复核，必须重新走检查链路：

```text
返回本次选定的 Word Skill 修正 DOCX
→ 如仍需 Word 原生版式复核，再将修正版 DOCX 按需提交 GitHub
→ AI 再次手动触发 workflow_dispatch
→ Word 重新渲染
→ PDF 重新回写
→ 获取新 PDF
→ 重新检查受影响文件
```

不得修改 DOCX 后继续沿用旧 PDF。

对于使用网盘/云盘承载 Office 工作文件的项目，Word 原生渲染和版式 QA 完成后，如本轮产生了新的最终 DOCX，应返回 `OFFICE_CLOUD_SYNC.md` 完成 Office 文件回写、对应 Markdown/文本同步和 `SYNC_MANIFEST.md` 更新；不得仅以 GitHub 中用于检查的 DOCX 或 PDF 作为本轮最终完成状态。

如果只修改一份正式文件，修正后的重点复核可以集中在受影响文件；若修改可能影响模板、公共样式或多份文档，则扩大到相应影响范围。

只有相关环节实际完成后，才能声称本轮自动化处理完成。如果本任务通过 PR 供用户审核，自动渲染成功或视觉 QA 通过都不等于用户已经批准合并。

## 十、异常处理

1. **Runner Offline / 长时间 queued：** 保留 DOCX 提交，说明尚未渲染；不要把等待 Runner 接单误判成 Word 处理慢。
2. **Word 渲染失败：** 保留 DOCX 和日志，不把错误或旧 PDF 当正式结果。
3. **字体/模板环境不一致：** 当前 PDF 不作为权威版式。
4. **PDF 生成成功、push 失败：** 按 Git/网络问题处理，不误判为排版失败。
5. **分支在渲染期间前进：** 比较源提交与最新 HEAD 的实际变更，并核对 DOCX、相关模板/样式、workflow/脚本和渲染配置等输入。影响渲染结果的输入发生变化时，基于最新输入重新渲染；仅无关文件变化时，确认渲染输入未变且目标 PDF 路径未被并发修改后，才可将 PDF 安全提交到最新分支。若目标 PDF 路径已被修改、无法确认输入是否变化或出现新的 ref 竞争，停止覆盖并重新协调；必要时重新渲染。禁止强推。
6. **Word 原生版式诊断出现大量 FAIL/WARN：** 先判断是否为规则误报；不得在未看最终 PDF 的情况下直接认定正式文件版式损坏。
7. **GitHub 二进制写入失败：** 说明真实限制，不擅自换存储方案。
8. **链路只完成一部分：** 明确区分 DOCX 已提交、Word 已渲染、PDF 已回写、PDF 已视觉检查等状态。

## 十一、组织级 runner

如果 self-hosted runner 注册在 GitHub Organization 级别，可按组织权限供该组织内多个仓库复用。每个仓库仍需有自己的触发 workflow 或其他调用方式；组织级 runner 只提供执行能力，不会自动让所有仓库具备 Word 渲染流程。

不同项目不应硬编码具体 Runner 电脑名称，只使用约定标签，例如：

```yaml
runs-on: [self-hosted, Windows, X64, word]
```

## 十二、最重要的默认判断

遇到 Word 自动化任务时，优先采用以下判断顺序：

```text
当前 Office 文件是否已经按项目规则确定需要进入 GitHub 自动化链路？
尚未确定 → 先按项目规则判断；使用网盘/云盘承载 Office 的项目按 OFFICE_CLOUD_SYNC.md 执行
已确定 → 继续本文件的自动化处理判断

当前任务是否按项目规则或用户要求，需要把 DOCX 提交 GitHub（包括为了 Word QA 提供输入）？
否 → 按项目规则保存 Office 工作文件，不提交 GitHub，也不触发 Runner
是 → 按 GIT_OPERATIONS.md 根据当前操作环境选择远程 Git Data API 或本地原生 Git 流程，并核验提交结果

当前任务是否需要真实 Word 格式 / 版式检查？
否 → DOCX 如有要求则正常提交；不触发 Word→PDF workflow
是 → 确认 DOCX 已进入 GitHub，再手动 workflow_dispatch，使用 Windows self-hosted runner

是否必须依赖 Microsoft Word？
是 → Windows self-hosted runner

Windows job 是否必须使用外部 Action？
通常否 → 原生 Git + Word + PDF push

PDF 是否已经成功生成？
是 → 优先回写仓库

是否真的需要 Word 原生版式诊断？
按当前任务和已知问题决定，不默认全量扫描

是否已经查看本轮最终 PDF？
否 → 不声称格式检查完成
```

这套判断优先于为了“流程看起来完整”而增加不必要的 Action、全量扫描、重复渲染和中间产物。