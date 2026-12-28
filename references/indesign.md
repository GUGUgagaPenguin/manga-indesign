# InDesign 自动化（Windows）

## 入口和准备

已验证 Windows 上使用 InDesign 2026 COM + ExtendScript，可直接读取和编辑真实 INDD 里的文字框。其他版本需使用正确的 COM ProgID；无法连接时通过该版本支持的脚本方式或 InDesign UI 进行等效操作。

先保存需要保留的已有编辑，核对原始 INDD 和链接图。复制 INDD 为工作副本并打开；同目录放副本通常可以保留相对链接，在别处复制时确认所有图像链接可用。不要随意保存、关闭或更改其他已打开的文档。

本 skill 带有的 [run-indesign.ps1](../scripts/run-indesign.ps1) 执行 [indesign.jsx](../scripts/indesign.jsx)。脚本要求目标 INDD 已经打开且为活动文档，严格核对完整路径。写入、运行脚本和 COM 操作遵循当前工作环境的文件访问权限。以下示例的路径均应替换为当前项目实际路径。

    & 'C:\path\manga-indesign\scripts\run-indesign.ps1' -JobFile 'C:\work\job.json'

其他可用 InDesign 版本可以通过 -ProgId 传入已确认的 COM ProgID。直接调用 ExtendScript 的方法如下：

    $app = New-Object -ComObject InDesign.Application.2026
    $app.DoScript('var d=app.activeDocument;d.name;',1246973031)

Windows 下执行脚本使用完整路径、UTF-8 文件和正确的引号。保留正常的工作环境，脚本临时设置 InDesign 交互级别及点单位并恢复；遇到字体缺失、缺图或意外错误须诊断原因。

## 1. 清点文档与样式

建立 UTF-8 JSON 任务文件：

    {
      "mode": "inventory",
      "document": "C:/work/manga-working.indd",
      "outputDir": "C:/work/temp/inspect",
      "pages": ["129", "130", "131"]
    }

pages 是 INDD 的页面标签（字符串）。清点时省略 pages 可读取整个文档。其他操作明确列出目标页面标签；脚本检查是否唯一且存在。不要直接使用文档索引代替标签。

输出 inventory.tsv 含 DOC、PAGE、FRAME、LINK、FONT、STYLE 几种记录。FRAME 记录包括页面、ID、文字、图层、相对于页面左上角的真实几何位置、宽高（点）、字体、字号、行距、段落/字符样式、竖横排、比例、描边、旋转 / 切变、填充及是否溢出。制表符和换行分别转义为 \t 和 \n。DOC 记录含路径、页数及 modified 状态。STYLE 记录提供现成样式名称，FONT/LINK 辅助检查可用性。

如有人工精修稿和精修前稿，分别打开、清点同一范围，按页、内容和几何位置比较，优先通过 ID 对照，再考虑拆框、删除和新增。不要依赖某一历史项目的 ID。批量操作前同时清点需保护页，结束后同样检查内容、几何位置、样式和链接无意外变化。

## 2. 导出校样和定位

把任务的 mode 设置为 proof，指定 pages；可加 dpi（默认 100）。outputDir 选择本轮独立校样目录。脚本按指定标签单页导出并生成 proof-index.tsv，包括 INDD 真实页标签、从 0 开始的文档索引、文件路径。文件名是从 1 开始的文档顺序，例如 proof-0134.jpg，必须依索引表匹配原图。

将清洁版 INDD 校样与日文参考图并排显示。如果原图包含裁边、出血、页码差或被缩放，应先根据真实 INDD 预览映射原图的气泡位置。

记录待放文字中心在校样上的像素坐标 (x, y)，以及该单页校样的尺寸 (W, H)。布局任务的 xFraction = x / W，yFraction = y / H。例如 717×1012 像素预览上中心 (375, 460) 对应 (0.5230, 0.4545)。必须使用单页实际区域，排除拼图外部标题和边距。框经过旋转或切变后的几何中心用于最终定位。

## 3. 新增或修改可编辑文字框

### 气泡候选试排

常规竖排对白可按[气泡试排指南](bubbles.md)在 apply 行中加入 bubble，替代下文默认框尺寸估算。

### 无模板建框

当文档没有适用的文字框时，在 apply 的 rows 中直接使用如下记录。先通过 InDesign 的 app.fonts 核对完整字体名称。JSON 中的 \t 对应字体名称和字重之间的制表符。

    {
      "page": "1", "action": "add", "layer": "字",
      "font": "方正黑体_GBK\tRegular", "size": 14,
      "text": "请问今天\n有什么安排？",
      "xFraction": 0.31, "yFraction": 0.17
    }

- 无模板 add 必须提供现有可见未锁定的 layer、已安装的 font 和正数 size。默认竖排，横排名牌用 horizontal: true。leading 为行距点数，新框默认字号的 120%。检查图层顺序和文档默认填充、边框、文字绕排是否合适。
- 无模板竖排默认启用 fitColumns。按最长列字符数 × 字号加 1 pt 估算框高，按列数和行距确定框宽，重排后核对列数与溢出，必要时每次增高 2 pt，最多试 5 次。适用于等字号、常规缩放、无内边距的中文竖排。复杂框使用 fitColumns: false 后人工校正。模板和 edit 默认保留普通适配方式，可显式提供 fitColumns: true 和 size 修复竖排框虚高，指定 leading 可保留特殊行距。
- 深底使用 glowPt 设置纸色外发光大小，普通音效可试 1.7 pt，暗底心声可试 2.7 pt。脚本显式启用 applied，使用正常混合、100% 不透明度、80% 扩展。省略沿用现有效果，0 关闭。检查导出图，避免光边盖住细线。
- apply-result.tsv 按输入顺序记录框 ID、文字、左对齐、实际与预期行列数、页面归属和框宽高。核对 overflow 为 false、leftAligned 与 pageOK 为 true、lines 与 expectedLines 一致。旋转后宽高为外接框尺寸。检查长短列差距明显的框，特别留意文字未溢出但框高仍接近初始值导致的偏移。

### 复用模板和编辑

先在稿件中选择人工精修文字框做稳定模板：普通对白、心理、旁白、强调字、音效及章节标题等。记录现行工作 INDD 内模板的 ID。对于尚无任何文字框的 INDD，根据文档现有样式和已安装字体手工或脚本建立少量模板，检查文字层及方向正确，并在试排中确认。示例：

    var d = app.activeDocument;
    var p = d.pages.itemByName("129");
    var t = p.textFrames.add();
    t.itemLayer = d.layers.itemByName("字"); // 使用实际文字层
    var b = p.bounds;
    t.geometricBounds = [b[0]+10,b[1]+10,b[0]+40,b[1]+30];
    t.parentStory.storyPreferences.storyOrientation = StoryHorizontalOrVertical.VERTICAL;
    t.contents = "试排文字";
    t.parentStory.texts[0].appliedParagraphStyle = d.paragraphStyles.itemByName("实际样式名");
    t.fit(FitOptions.FRAME_TO_CONTENT);

应结合文档真实标尺单位、方向、字号、样式组和图层调整上述示例。新建模板可直接作为对应页中的试排文字。工作中未使用的临时模板最终应去除。

apply 任务示例（ID、坐标和字号仅示例，必须根据当前文件和逐页原图确定）：

    {
      "mode": "apply",
      "document": "C:/work/manga-working.indd",
      "outputDir": "C:/work/temp/batch-a",
      "pages": ["129", "130"],
      "rows": [
        {
          "page": "129",
          "action": "add",
          "templateId": 12345,
          "text": "好久\n不见！",
          "xFraction": 0.68,
          "yFraction": 0.42,
          "size": 14
        },
        {
          "page": "130",
          "action": "edit",
          "frameId": 12346,
          "templateId": 12347,
          "text": "怎么回事?!",
          "xFraction": 0.27,
          "yFraction": 0.73,
          "size": 22,
          "rotation": 0,
          "shear": 0
        }
      ]
    }

- 带 templateId 的 add 复制独立文字框到目标页，继承样式、方向和文字层。edit 修改经检查在目标页的现有独立文字框，需要 frameId。如仅调整现有框，省略 templateId 以保留其现行基本样式。模板必须稳定有效，避免在同批次改动后又引用到已变形的模板。
- text 实际中文，JSON 字符串中的 \n 表示强制分列或分行，脚本将其转换成 InDesign 段落分隔符。每个独立子泡创建一条记录。连泡拆框时可编辑原框并增加新框，确保文字没有重复或缺失。
- xFraction 和 yFraction 是页面坐标比例；size 为真实点字号；rotation、shear 为角度；horizontalScale、verticalScale 为百分比；strokeWeight 为描边点数。后三组数值均可选，省略时随模板或当前文本框。
- 竖排时，“ 和 ” 分别换成 ﹃ 和 ﹄，先把连用的 ！？ 换成半角 ?! 并将两字符作为一组设置直排内横排（tatechuyoko），再把单独的 ？ 换成半角 ? 并设置直排内横排。单独的 ！ 换成半角 ! 并设置直排内横排。每组 —— 合并为一个 —，仅将这个字符的垂直缩放设为 200%。以上规则只适用于竖排，横排的标点、缩放和直排内横排属性均不改动。断列不得拆开组合标点。校对时按此规则转换译稿副本再比较，保留原 TXT。
- 新建模板字体、颜色、描边、字重等先在 INDD 内调好，复杂双描边音效可用多个模板框；脚本不自动重构画面或修底图。
- 脚本检查页范围、框 ID、坐标、重复编辑和独立故事等条件，整个批次在一个 InDesign 撤销步骤内运行。输出 apply-result.tsv 记录新增 ID、内容、是否溢出。apply 不自动保存。
- 如果操作中断或某行失败，读取报告和当前 inventory，确认哪些行已完成。必要时通过该批次撤销操作恢复，然后修复问题再执行。不要对同一批次直接盲目重跑 add，避免重复文字框。对后续细调使用新的 edit 行和真实 ID。

## 4. 视觉修正与保存

重复 proof 导出，按参考图与人工精修样本逐页审阅。发现问题通过 edit 重新摆放，或使用专门 ExtendScript 操作同页文字框。经过调整的页重新输出校样。

清点并确认范围内无溢出、字体与链接无异常，抽查或比较范围外文字框。若使用了 InDesign 自带预检，也检查意外缺字和链接问题。确认当前活动文档准确，保存可用 mode: "save"（指定 document、outputDir 与已确认的 pages），这是对该整本文档的保存操作，因此必须先核对编辑范围和当前文档。再通过 inventory 检查 DOC 的 modified 状态、输出文件是否存在、页数及项目实际交付路径。

## 已实测与限制

2026 版 Windows InDesign 上真实验证了清点、单页 JPEG 输出、模板复制、既有竖排文字框修改、标点处理、保存。另用独立 INDD 测试副本验证新增及编辑文字无溢出。不同版本、字体、复杂线程故事、特殊图层或文档布局需先小范围验证。脚本提供确定性的机械操作，翻译、字体选择、气泡划分、视觉位置和终稿校样由执行任务的模型结合原图负责。
