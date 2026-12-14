# PPT Master

用于投委会、并购尽调和项目汇报的 PowerPoint 母版与生成工具。使用 JSON 填写内容，输出包含原生幻灯片母版、版式和文本占位符的 16:9 PPTX。

## 快速开始

需要 Python 3.9 或更新版本，无第三方依赖。在仓库根目录运行：

```bash
python3 ppt_master.py examples/investment-review.json investment-review.pptx
```

打开 [生成示例](examples/investment-review.pptx)，在 PowerPoint 的 **视图 → 幻灯片母版** 可以查看共用主题和四种版式。在普通视图下可以编辑标题及正文，也可以通过 **开始 → 版式** 为新幻灯片选择相应布局。示例采用通用内容。

## JSON 字段

根对象包含 `slides` 数组。每页填写 `layout` 和其对应字段。

| layout | 版式 | 必填字段 |
| --- | --- | --- |
| `cover` | 封面 | `title`、`subtitle` |
| `section` | 章节页 | `title`、`subtitle` |
| `content` | 标题与正文 | `title`、`bullets` |
| `columns` | 双栏对照 | `title`、`left_heading`、`left`、`right_heading`、`right` |

`bullets`、`left`、`right` 为字符串数组，其余字段使用单行字符串。请用短标题，并将过多的正文分到多页。运行时会替换指定路径的既有输出文件。

在 [ppt_master.py](ppt_master.py) 中修改 `COLORS`、`FONT`、`CJK_FONT` 和 `LAYOUTS`，可更新全局配色、字体和版式位置。字体由编辑设备提供。图表和公司标识可在 PowerPoint 中根据具体项目另行添加。

[项目看板](https://github.com/users/zc3260733/projects/1/views/1)
