# 运行与移交

在宿主允许的工具中选择。现有 PPT 必须使用能保护源对象的编辑路径。脚本不联网，不会根据题目自己完成研究或排版。由智能体把策划写成项目的具体对象计划，或在宿主原生制作工具中实现。终端的路径应使用引号。脚本路径相对于技能根，输出指向独立的项目目录。

## 按能力选择

- 平台提供指定的制作器时，遵守平台规则。没有指定时可选脚本。Python 3.10+，建议隔离环境。基础审计和对比只需标准库。
- 新建跨平台基础稿可用 portable.py，需 python-pptx 1.0.2。不依赖 PowerPoint。使用 build.md 的对象格式，所有图放在计划文件所在目录或子目录中。标题与页脚的默认值仅供测试，正式稿应按设计设置。所选字体必须在放映端可用。默认中文字体可用 cjk 覆盖。
- Windows 装有桌面 PowerPoint 和 pywin32 时可用 build.py 和 links.py。它们只支持 build.md 所列基本对象，无法处理新增的 chart 和 table。只处理可信源文件和本地路径。
- 已有 PDF 时可用 check.py 加 --pdf 做预览。Windows 原生导出使用 --export。两种预览均需 PyMuPDF 与 Pillow。其他系统可用可用的办公软件导出 PDF，再与 PPTX 配对检查。没有渲染器时只做结构检查，列出未验证项。

## 可运行示例

    python -B scripts/portable.py assets/Research.json /path/to/project/demo.pptx
    python -B scripts/check.py /path/to/project/demo.pptx /path/to/project/new-audit
    python -B scripts/compare.py /path/to/project/before.pptx /path/to/project/after.pptx

示例另有 Engineering.json（原生表格）、Personal.json（文字与跳转）和 example.json（线条和栏目）。都只是功能样例。不要在不同题目中复用同一组演示数据。新建输出须用新路径。compare 返回 0 表示所比较字段未变，1 表示检测到差异或运行异常，需看报告。它按页序比较文字、图片数、备注、内部跳转及全包媒体和嵌入对象的字节摘要，不能判断样式、图片所在页、内容准确性或播放状态。

原生图表对象示例

    {"type":"chart","box":[90,160,720,280],"categories":["A","B"],"series":{"Error (ms)":[3,2]},"line":false}

原生表格对象示例

    {"type":"table","box":[90,160,720,210],"rows":[["Metric","Value"],["Count",12]]}

图表需有原始数据。有多系列时检查图例和系列映射。单系列单位写入可见标题或标签。表格保持矩形并检查列宽。两种构建器均需逐页渲染和手工修正。阅读不受信任的 JSON 前检查路径、外部资源和公式。不要把第三方脚本当作素材运行。
