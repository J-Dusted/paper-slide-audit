# 从真实数据补图并核对成稿

使用 Python 3.10+、python-pptx 1.0.2、PyMuPDF 1.26.5。导出使用 PATH 中的 soffice 或 libreoffice，也可传入实际 Office 导出的 PDF。相对输入路径基于各自 JSON 所在目录，输出使用新目录。

visuals.json 是对象数组。下列是独立接口示意，每个位置都要根据实际模板调整。CSV 首行是列名，第一列是类别。表格按字符串写入，图表只接收有限数值，百分比须按实际数值与显示格式区分。图表只支持单绘图区分类轴的 column、bar 或 line。保留连续横轴时另用原生 XY 图。切勿把示意数据带入成稿。

~~~json
[
 {"page":1,"kind":"column","box":[1,2,7,4],"file":"data.csv","axis":"Time (s)","loc":"p.3 Table 2","alt":"Time by method"},
 {"page":2,"kind":"table","pt":18,"box":[1,2,7,3],"file":"table.csv","loc":"p.4 Table 3","alt":"Estimates and intervals"},
 {"page":3,"box":[1,2,7,4],"file":"paper.pdf","physical_page":5,"crop_pt":[40,100,500,310],"loc":"Fig. 2b","alt":"Original panel with axes"}
]
~~~

PDF 矩形按零旋转页、左上原点、点数 [左,上,右,下] 裁取，必须保留单位、坐标、图例和比例尺。替换现有同类图表数据时补 replace_id 数字，box 填原框，保留原位置和样式，重新核对轴范围、单位和图例。visuals.json 输出列出来源、哈希和对象位置。检查已回读系列、分类、缓存与工作簿关系。必要时另解压核对嵌入表内单元格。

review.json 为源材料核对表。每一页都列出，模板与旧稿按实际情况提供。示意如下。

~~~json
{"template":"goal.pptx","starter":"old.pptx","budget":60,"pages":[
 {"old":1,"locked":true,"source":"Methods p.2","seconds":20,"anchors":["Protocol"],"numbers":[]},
 {"old":2,"allow_ids":["2","4"],"source":"Table 2 p.3","claim":"Shorter duration","seconds":35,"anchors":["Time"],"numbers":["12"],"quotes":[{"file":"paper.pdf","page":3,"quote":"12 s"}],"avoid":["obsolete caption"],"charts":1,"cues":["seconds"]}
]}
~~~

old 按原播放顺序从 1 开始。重排或迁移可省略 allow_ids，未改页设 locked；检查备注、媒体、布局链和对象差异，检查 unmapped_starter_pages。allow_ids 使用字符串形状编号。原文 quotes 匹配物理页的提取文本，无法命中时需打开原图确认。附加 native_tables、charts 或 min_images 可核对数量。numbers 只列可编辑正文和表格中应有的数字，图表、页脚、引用号及图片里的数字另外核对。版式指纹忽略关系编号，不能证明所有装饰完全相同。PDF 文本框交叠、换行、数学符号、脚注和字体替换可能引起误报或漏报，逐页查看 PNG。涉及主张强度、遗漏证据及学科判断须读原文裁决。
