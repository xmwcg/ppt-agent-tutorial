# 专用的PPT agent工作流制作和开发教程

> **写给谁看的：** 完全零基础的小白，不懂代码也能照着做  
> **学完能达到：** 30分钟做出专业级PPT，能直接拿去给客户演示  
> **更新时间：** 2026年7月  
> **作者：** 一人公司 · Linux云计算背景

---

## 先说结论（给你吃颗定心丸）

不用会代码，不用懂设计，跟着教程做，**30分钟后你手里会有一份专业PPT**。

所有工具都是**免费**的，不需要买 Gamma 会员，不需要会 Photoshop。

---

## 第一步：先选一个工具（照着选就行）

你只需要回答一个问题：**你平时用手机多还是电脑多？**

| 你的回答 | 该用哪个工具 | 为什么 |
|---------|------------|------|
| 我主要用电脑，会一点代码 | **python-pptx** | 最稳定，做出来的PPT最像人做的 |
| 我主要用电脑，会JS/前端 | **PptxGenJS** | 生成速度快，适合批量做 |
| 我不想装软件，要网页版 | **reveal.js** | 打开浏览器就能用，还能录屏直播 |
| 我完全不懂技术 | **presenton** | 有界面，点几下就出来 |

> **推荐小白直接选：python-pptx**  
> 理由：教程最全，出错最少，做出来的PPT最稳。

---

## 第二步：安装（复制粘贴就行）

### 如果你选了 python-pptx（推荐）

**第1步：** 按 `Win+R`，输入 `cmd`，回车  
**第2步：** 复制下面这行，粘贴进去，回车：

```bash
pip install python-pptx
```

看到 `Successfully installed` 就是装好了。

**第3步：** 再复制这行，验证一下：

```bash
python -c "import pptx; print('装好了')"
```

---

## 第三步：生成你的第一份PPT（直接复制代码）

把下面的代码**整段复制**，保存成 `my_first_ppt.py`，然后双击运行：

```python
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# 新建PPT（16:9宽屏）
prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

# ── 封面 ──
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0x0D, 0x11, 0x17)

title = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11), Inches(1))
title.text_frame.text = "在这里写你的PPT标题"
title.text_frame.paragraphs[0].font.size = Pt(44)
title.text_frame.paragraphs[0].font.bold = True
title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0xD4, 0xA0, 0x60)

subtitle = slide.shapes.add_textbox(Inches(1), Inches(3.8), Inches(11), Inches(0.6))
subtitle.text_frame.text = "在这里写副标题"
subtitle.text_frame.paragraphs[0].font.size = Pt(18)
subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(0x58, 0xA6, 0xFF)

# ── 内容页 ──
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
slide2.background.fill.solid()
slide2.background.fill.fore_color.rgb = RGBColor(0x0D, 0x11, 0x17)

slide2.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.6)).text_frame.text = "第一页内容"

items = ["要点一：写在这里", "要点二：写在这里", "要点三：写在这里"]
for i, item in enumerate(items):
    tx = slide2.shapes.add_textbox(Inches(1), Inches(1.3 + i*0.8), Inches(11), Inches(0.6))
    tx.text_frame.text = item
    tx.text_frame.paragraphs[0].font.size = Pt(16)
    tx.text_frame.paragraphs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# 保存
prs.save("我的第一份PPT.pptx")
print("✅ 生成完毕！文件叫：我的第一份PPT.pptx")
```

**改哪里？** 只需要改两处：
- 第14行：把 `"在这里写你的PPT标题"` 改成你的标题
- 第35行：把要点内容改成你的内容

改完保存，双击运行，桌面就多了一个 `我的第一份PPT.pptx`。

---

## 第四步：让PPT好看（配色方案，直接抄）

| 用途 | 颜色代码 | 效果 |
|------|---------|------|
| 背景 | `#0D1117` | 深黑蓝（专业感） |
| 主标题 | `#D4A060` | 金色（高级感） |
| 副标题 | `#58A6FF` | 蓝色（科技感） |
| 正文 | `#FFFFFF` | 白色（清晰） |

> 这个配色是苹果/Microsoft 发布会同款深色风，直接用就行。

---

## 第五步：做PPT的黄金流程（小白照着做）

```
1. 先想好PPT要讲什么（写在纸上也行）
2. 把内容分成几页（每页只讲一件事）
3. 复制上面的代码模板
4. 把内容填进去
5. 运行，得到 .pptx 文件
6. 用 PowerPoint 打开，微调字体/图片
7. 完成 ✅
```

---

## 常见问题（你一定会遇到的）

### Q：中文字体显示成方块？
A：在代码里加这行（在 `font.size` 后面加）：
```python
tx.text_frame.paragraphs[0].font.name = "Microsoft YaHei"
```

### Q：想加图片怎么办？
A：加这一行（放在 `prs.save` 之前）：
```python
slide.shapes.add_picture("你的图片.jpg", Inches(1), Inches(2), Inches(6))
```

### Q：想加表格怎么办？
A：用这个模板（直接复制）：
```python
table = slide.shapes.add_table(3, 3, Inches(1), Inches(2), Inches(8), Inches(3))
table.table.cell(0,0).text = "第一行第一列"
table.table.cell(0,1).text = "第一行第二列"
```

### Q：做出来的PPT像模板，不够独特？
A：改三个地方就能脱胎换骨：
1. 换个深色背景（不要用白色）
2. 标题用英文+中文副标题
3. 每页不超过3个要点（多了没人看）

---

## 进阶：做成网页版（可以录屏直播）

如果你需要用**网页版PPT**（适合直播/录屏），用这个工具：

**reveal.js** — 写HTML = 写PPT，按 `F` 全屏，按 `S` 开演讲者视图（看备注），按 `B` 黑屏暂停。

```html
<!-- 保存成 demo.html，双击打开就能用 -->
<!DOCTYPE html>
<html>
<head>
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/reveal.js@5.1.0/dist/reset.css">
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/reveal.js@5.1.0/dist/reveal.css">
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/reveal.js@5.1.0/dist/theme/black.css">
</head>
<body>
<div class="reveal">
<div class="slides">
  <section data-background-color="#0D1117">
    <h1 style="color:#D4A060;">你的标题</h1>
    <p style="color:#58A6FF;">你的副标题</p>
  </section>
</div>
</div>
<script src="https://cdn.jsdelivr.net/npm/reveal.js@5.1.0/dist/reveal.js"></script>
<script>Reveal.initialize({hash:true,slideNumber:true});</script>
</body>
</html>
```

**直播快捷键（记住这几个）：**
| 按键 | 功能 |
|------|------|
| `F` | 全屏（直播必按） |
| `S` | 演讲者视图（看备注/下一页预览） |
| `B` | 黑屏暂停（讲完一页按一下） |
| `→` | 下一页 |
| `←` | 上一页 |

---

## 资源汇总（收藏这个表格）

| 工具 | 适合谁 | 免费吗 | 链接 |
|------|-------|--------|------|
| python-pptx | 小白/Python用户 | ✅ | github.com/scanny/python-pptx |
| PptxGenJS | 前端/JS用户 | ✅ | github.com/gitbrent/PptxGenJS |
| reveal.js | 直播/录屏用户 | ✅ | revealjs.com |
| presenton | 完全不懂技术 | ✅ | github.com/presenton/presenton |

---

## 最后说一句

这个教程里的代码，**全部可以直接复制运行**，不需要理解每一行是什么意思。

先做出第一份PPT，再慢慢改，比看10篇教程都有用。

有问题直接问 AI：**"帮我用 python-pptx 生成一个关于[你的主题]的PPT"**，AI 会直接给你代码。
