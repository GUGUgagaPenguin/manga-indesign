# 漫画 InDesign 自动嵌字 Skill

面向漫画汉化和排版工作者的 Codex Skill。结合漫画原图、已修图的 Adobe InDesign 文档与译稿，辅助完成翻译、嵌字、精修和校样，输出可继续编辑的 INDD 文档。

[在哔哩哔哩观看 InDesign 漫画自动嵌字演示](https://www.bilibili.com/video/BV12nSWzSEuA)

## 功能

- 以现成 TXT 译稿逐页嵌字，或根据日文漫画原图翻译为简体中文并排版。
- 识别页码与图像对应关系，支持指定页范围、续做及保留精修页。
- 新建或复用真实可编辑的文字框，支持横排、竖排、段落与字符样式、音效、描边及外发光。
- 清点文字框、字体、图像链接和样式，导出逐页 JPEG 校样，检查溢出与排版问题。
- 交付工作副本、按页 UTF-8 TXT 译稿和校样。

## 运行环境与依赖

| 项目 | 要求 |
| --- | --- |
| 操作系统 | Windows，原流程已在 Windows 上验证 |
| Adobe InDesign | 2026 版已验证，其他版本需核对 COM ProgID 和脚本接口 |
| Codex | 支持 Skills 和本地文件、PowerShell 执行的 Codex 环境 |
| PowerShell | Windows PowerShell 或具备 Windows COM 支持的 PowerShell |
| 其他 | 自行准备漫画参考图、已修图 INDD、所需字体及可选 TXT 译稿 |

脚本使用 InDesign COM 和 ExtendScript，无需另外安装 Python、Node.js 或第三方脚本库。Skill 本身不要求额外配置 API Key。Codex 与 Adobe InDesign 的账户、订阅和使用费用按各自服务规则办理。

## 安装方法

1. 打开[最新正式版](https://github.com/GUGUgagaPenguin/manga-indesign/releases/latest)，下载附件中的 `manga-indesign-v版本号.zip`。
2. 解压后确认 `manga-indesign` 文件夹中直接包含 `SKILL.md`、`agents`、`references` 和 `scripts`。
3. 将整个文件夹复制到以下任一 Skills 目录（不存在时可新建）。

   - 用户级，适用于自己的所有项目：`%USERPROFILE%\.agents\skills\manga-indesign`
   - 项目级，仅适用于当前项目：`<项目目录>\.agents\skills\manga-indesign`

   也可使用 Windows 文件资源管理器，在地址栏输入 `%USERPROFILE%\.agents\skills` 后粘贴文件夹。

4. 在 Codex 中重新打开会话或刷新 Skill 列表，检查是否可以选择或输入 `$manga-indesign`。

安装位置参考 [Codex Agent Skills](https://developers.openai.com/codex/skills)。

## Codex 使用方法

1. 在本机启动 Adobe InDesign。准备原文参考图、修图完成的 INDD 和译稿（如有），确认图像链接与所需字体可用。
2. 在 Codex 打开漫画项目目录，调用 `$manga-indesign`，告诉它参考图、原始 INDD、译稿及输出位置、页码范围、语言和排版要求。
3. 按提示确认工作副本。新项目先试排有代表性的页面，根据校样确认样式；已有精修样本时可指定复用。
4. Codex 根据任务生成 JSON，并通过自带的 PowerShell 脚本调用 InDesign，执行清点、校样导出、嵌字和保存。
5. 对照原图与译稿逐页检查效果，完成修正后交付 INDD、TXT 和 JPEG 校样。

### 示例提示词

已有译稿，批量嵌字：

> $manga-indesign 请按项目中的 TXT 译稿和参考图，为已修图的 INDD 第 5–12 页嵌字。先复制 INDD 为工作副本，保留原稿和已有精修页。使用文档中的文字层及已安装字体，先试排 3 页让我确认样式，然后完成其余页面并导出逐页校样。

翻译并嵌字：

> $manga-indesign 请将指定范围的日文漫画原图翻译为简体中文，按实际阅读顺序核对对白、旁白、小字和拟声词，将译文排入修图后的 INDD 工作副本。交付可编辑 INDD、按页 UTF-8 TXT 和校样。

续做和精修：

> $manga-indesign 参照当前 INDD 前 3 页人工精修样本，继续第 4–10 页。保持已确认的字体、字号和音效风格，检查文字框溢出、气泡边界、文字完整性与链接状态。

## 目录结构

```text
manga-indesign/
├── SKILL.md
├── README.md
├── agents/
│   └── openai.yaml
├── references/
│   ├── indesign.md
│   └── typesetting.md
└── scripts/
    ├── indesign.jsx
    └── run-indesign.ps1
```

有自定义自动化需求时，可阅读 [InDesign 自动化说明](references/indesign.md) 和 [漫画排版与校样](references/typesetting.md)。

## 注意事项

- 请在工作副本中操作，并保留原始 INDD 与关联图像。脚本会核对活动文档和任务指定的完整路径。
- 字号、字体及示例坐标仅供参考，应按现有文档的实际页幅、文字层、字体和样式调整。此下载包不含商业字体，使用字体时请遵循其授权。
- Skill 使用现有修图稿。复杂背景修复、原画重绘等需另行处理。
- 自动化结果仍需逐页人工校样，尤其是译文准确度、气泡和音效位置、竖排标点、字体缺失、文字溢出、图像链接等。
- 批量 apply 操作不会自动保存；遇到部分失败时先检查报告与当前 INDD，再决定是否撤销和重试，避免重复新增文字框。
- 只在自己有权处理的漫画、译稿及相关素材上使用。
- macOS 和其他 InDesign 版本尚未验证，不能直接使用本包的 Windows COM 调用方式。

## 许可证

本 Skill 采用 MIT 许可证，详见 [LICENSE](LICENSE)。
