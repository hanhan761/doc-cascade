# doc-cascade

![Document pages cascading across a dark blue background](assets/doc-cascade-hero.png)

# Word / PDF 瀑布展开插图脚本

这个脚本的目标不是做 PPT，而是把真实 Word / PDF 页面渲染成一张可直接插入汇报、网页或文档的最终插图。

## 当前业务流程

1. 用户把 `.doc` / `.docx` / `.pdf` 放进 `input_words/`
2. Word 先转成真实 PDF
3. PDF 每一页转成高清 PNG
4. 同一份文档从首页到尾页，按页序从左到右做“瀑布牌”式展开
5. 一次只展开一份文档
6. 如果 `input_words/` 有多份文件，就分别输出多张最终插图

也就是说：

- 不是多个文档一起并排
- 不是只做封面卡片
- 不是只展示前 3~5 页
- 而是单个文档的全部页面，按页序展开

## 运行方式

```powershell
python .\word_showcase_builder.py
```

常用参数：

```powershell
python .\word_showcase_builder.py --theme slate
python .\word_showcase_builder.py --dpi 260
python .\word_showcase_builder.py --max-pages 12
python .\word_showcase_builder.py --soffice-path "C:\Program Files\LibreOffice\program\soffice.exe"
python .\word_showcase_builder.py --poppler-path "C:\poppler\Library\bin"
```

说明：

- `--max-pages 0` 是默认值，表示从首页到尾页全部展开
- `--max-pages N` 只在你想临时截断超长文档时使用
- 旧参数 `--stack-pages` / `--gallery-pages` 仍可用，但现在等价于 `--max-pages`

## 输出结果

输出目录：

```text
output/
  final/
    word_gallery.png
    word_gallery.jpg
    <document_name>_gallery.png
    <document_name>_gallery.jpg
  temp/
    pdf/
    page_images/
    page_cards/
  logs/
    run.log
```

规则：

- 每个输入文档都会生成自己的最终图：
  - `output/final/<document_name>_gallery.png`
  - `output/final/<document_name>_gallery.jpg`
- 如果本次只处理 1 份文档，还会额外生成通用别名：
  - `output/final/word_gallery.png`
  - `output/final/word_gallery.jpg`

## 依赖

Python：

```powershell
pip install pillow numpy opencv-python pywin32
```

系统依赖：

- Word 转 PDF
  - 推荐：LibreOffice headless
  - 备选：Windows + Microsoft Word COM
- PDF 转 PNG
  - 需要 `pdftoppm`
  - Windows 可安装 Poppler：

```powershell
winget install oschwartz10612.poppler
```

## 处理原则

- 不解析 Word 文本
- 不重排版
- 所有可见页面都来自真实 Word / PDF 渲染结果
- 透视和阴影只在图像层做轻微处理
- 最终视觉是“单文档、多页面、左到右整齐瀑布展开”
