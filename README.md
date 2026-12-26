# LabelCut · 医药样品标签

用 Codex 或 Python 把 Excel 打样表排成英文样品标签，生成可直接打印、裁切的 A4 PDF。默认每款印 4 张，4 款刚好排满一张 A4。整张纸沿 1 条竖线和 7 条横线裁开，四边无需修剪。

**演示数据**　下图和示例工作簿中的品名、批号、规格和日期均为虚构。

<img src="examples/preview.png" alt="演示数据，四种虚构样品各四张的 A4 打印预览" width="430">

## 在 Codex 里使用

下载 [项目 ZIP](https://github.com/jedliuai/pharma-sample-label-skill/archive/refs/heads/main.zip)，将解压后的项目目录改名为 `labelcut` 文件夹，放到 `~/.codex/skills/` 下。确认 `~/.codex/skills/labelcut/SKILL.md` 存在。如果设置了 `CODEX_HOME`，请使用该目录下的 `skills`。安装下方的 Python 依赖后，在新会话里输入这句话。

> 用 $labelcut 把当前目录的打样列表做成 A4 满版标签，每款 4 张，PDF 放在表格旁边。

## 本地试跑

需要 Python 3.10 或更新版本，以及本机的 Times New Roman 字体。进入项目目录，在同一 Python 环境依次执行以下命令。

```sh
python -m pip install -r requirements.txt
python examples/demo.py
python scripts/labels.py demo.xlsx
```

示例脚本会写入虚构的 `demo.xlsx`，生成的 `demo-A4满版标签.pdf` 和它在同一目录。已有同名文件会保留。程序在本地处理数据，无需账号或 API 密钥。项目未分发字体文件。

## 准备表格

下表使用演示数据。第一行是列名，顺序不限。每行对应一个产品批次，可以有额外的序号列。脚本读取所选工作表的所有数据行，包括隐藏和筛选掉的行。

| 品名 | 规格 | 批号 | 生产日期 | 有效期 | 装量 |
| --- | --- | --- | --- | --- | --- |
| Cedar Sample | 10g | DEMO-001 | 01/2026 | 01/2028 | 10 pcs |

- 品名与规格印在首行。装量、批号、生产日期和有效期依次印在下方。
- 批号推荐存为文本。数值型批号支持纯零格式，如 `000000`。已被 Excel 丢弃的前导零无法自动恢复。
- 日期接受 Excel 日期或 `MM/YYYY` 文本，打印精度为月。请输入确定值，遇到公式或空字段会提示单元格位置。
- 默认使用 Times New Roman 12 磅。长品名自动换行，必要时缩到 10 磅。字体缺字或仍放不下时会停止并提示。

## 可选参数

```sh
python scripts/labels.py "样品.xlsx" --sheet "清单" --copies 2 --output "样品第二版.pdf"
```

| 参数 | 用途 |
| --- | --- |
| `--sheet` | 选择工作表，多工作表时需要指定 |
| `--copies` | 每行份数，默认 4 |
| `--font` | 本机 TrueType 字体路径。中文品名请指定支持中文的 .ttf 文件 |
| `--output` | 新 PDF 的路径，默认放在原表旁边 |

## 打印与检查

选 **A4 纵向、实际大小 100%**。每张卡 105 × 37.125 毫米。普通打印机可能略去裁切线最末端，沿直线延伸到纸边即可。超过 16 张自动分页，末页余格留空。

先核对 PDF 的批号、日期和打印份数。可运行 `python -m unittest discover -s tests -v` 进行测试。缺少 Times New Roman 时，可将环境变量 `LABEL_FONT` 设为测试用 .ttf 路径。

---

<!-- jedliuai-footer -->
由 **[杰德Jed](https://jedliuai.com/)**（Jed Liu）维护 · 用 AI 重构工作、生活与创作。<br />
[全部开源项目](https://jedliuai.com/lab/#open-source) · [GitHub](https://github.com/jedliuai) · [YouTube](https://www.youtube.com/@jedliuai)
