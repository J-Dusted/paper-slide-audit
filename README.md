# Paper Slide Audit 1.0

从 SKILL.md 开始。把该目录交给能读取论文、运行 Python 和查看渲染页的 Agent。调用示例为“请用 paper-slide-audit 审核原稿，按随附任务书与模板生成汇报，交付逐页依据和真实预览”。Agent 负责理解论文及完成具体输出契约，脚本只处理确定性步骤。无需联网服务。

## 环境和接口

推荐 Python 3.10+，本地验证 python-pptx 1.0.2。可联网时用 python -m pip install python-pptx==1.0.2 PyMuPDF 安装 PyPI 包。PDF 可改用系统 Poppler 的 pdftotext。自动渲染需要 PATH 上的 LibreOffice Impress 和上述 PDF 提取器。字体和 OCR 数据按材料语言准备。受限环境先探测现有工具，无需为版本一致强制升级。若缺 python-pptx，使用现有 Office API 或 zipfile + XML 在原稿副本按形状 ID 更新 a:t，保留样式、关系、母版和备注，独立完成同样的核验。不要把无法运行的命令记作成功。

以下命令在可写工作目录执行。S 指安装目录，路径以工作目录为基准。先用 inspect 输出页面尺寸、全部母版的展开版式编号、原页形状 ID、占位符 idx、类型和英寸坐标。extract 输出物理页号到文本，文本输入以换页符分隔。扫描件可另建逐页 OCR 文本供搜索，映射仍指回原 PDF 并标注 OCR 和目核结果。

## 最小示例（合成数据，仅演示接口）

在测试目录运行，勿在正式输出中运行。默认模板来自 python-pptx。

```sh
S=/skills/weekly-skill
python - <<'PY'
from pptx import Presentation
from pathlib import Path
p=Presentation()
p.slides.add_slide(p.slide_layouts[1])
p.save("test.pptx")
Path("source.txt").write_text("同一设备，固定负载，每种方法重复三次。表 1 中位耗时：甲 12 ms，乙 9 ms。",encoding="utf8")
PY
python "$S/deck.py" inspect test.pptx > inventory.json
python "$S/deck.py" extract source.txt pages.json
python "$S/deck.py" build "$S/example.json" demo
python "$S/deck.py" render demo
```

示意输出为 2 60 []，表示两页、合计 60 秒、当前自动检查无警告。demo/talk.pptx 包含可编辑文字、表格和讲者备注。evidence.json 按页保留计划和回读文字，audit.json 记录版本、哈希、原页、删页和警告。render 成功后生成 talk.pdf，更新 PDF 页数及可能缺字清单。示意页 2 的验收基准为表 1 中甲 12 ms、乙 9 ms，各自对应正确行，结论仅适用于该负载，备注不作显著性推断。可将乙改成 90 ms 而保持证据不变，重跑应提示 9 ms 缺失。

## 真实输入

复制 example.json 到工作区重写，勿沿用数据。base 是普通 .pptx，.potx 先用合适的 Office 软件实例化。sources 为短名到可读 PDF 或 UTF-8 文本的映射。budget 是秒数，count 只在确切页数时填写。slides 顺序即成稿顺序。

- 每页二选一。reuse 为从 1 开始的原稿页码，最多用一次。layout 是 inspect 输出中从 0 开始的版式号。**未列出的原页会被移除**，用前逐一核准，另查节、内部跳转与隐藏页。fill 键为占位符 idx 字符串，或 # 加形状 ID，值为纯文本，换行分段。pt 可用相同键指定磅值。替换会重写段落和整段讲者备注，预先合并需保留的内容。富文本、链接和特殊字段另行编辑。
- add 可省略。每项 box 为左、上、宽、高（英寸）。用 text 与 pt 加文字，cells 二维字符串与 pt 加原生表，file 与 alt 等比放原图。仅在模板允许的空白区使用。复杂版式先计算边界并复查原有对象。
- 每页 evidence 是非空数组。quote 需在指定物理页可检索。图像证据给出图注原句并另记目核依据。values 为字符串数组。原文无明示数值时勿用图上估读值冒充。警告页 0 指全局。字符串比对可能受换行、连字、OCR 影响，无法识别所有多余数字或错行，必须人工或由 Agent 对照原图验收。
- build 在指定目录写固定名文件，修订使用新目录避免旧 PDF 混入。没有实际渲染时 audit.render 保持 pending。脚本不生成通用 result.json，Agent 应按当前案例真实字段组装，另记格式变化、字体、运行限制和修正记录。升级 python-pptx 后先复跑示例，重点测试依赖内部 XML 接口的换序、段落与删页。
