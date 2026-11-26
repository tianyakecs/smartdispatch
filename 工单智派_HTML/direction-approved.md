# direction-approved.md — 工单智派 HTML deck

## 展示了哪几版

三版各 2 页代表页（封面 + 边界与客户用户页），统一 1920×1080、统一 deck 外壳。

| 版 | 方向 | 目录 | 截图 |
|---|---|---|---|
| A | Isotype 墨底票据图 | `design-demos/dir-1/` | `shots/dir-1-cover.png`、`shots/dir-1-boundary.png` |
| B | 吕敬人书页旁注（朱批 = 待核实） | `design-demos/dir-2/` | `shots/dir-2-cover.png`、`shots/dir-2-boundary.png` |
| C | 《互联网趋势报告》式结论带 + 满幅图 | `design-demos/dir-3/` | `shots/dir-3-cover.png`、`shots/dir-3-boundary.png` |

## 用户的选择（原话）

> c

## 落档

- 选定：**C · 结论带 + 满幅图**（`design-demos/dir-3`）。
- C 的两页 showcase 定为 grammar，其余 3 页（现状与目标、评判标准、价值）照此补齐，合成 5 页：
  `deck/slides/01-cover.html` → `02-status-goal.html` → `03-boundary.html` → `04-criteria.html` → `05-value.html`，外壳 `deck/index.html`。
- grammar：顶部 136px 墨色结论带（一整句结论 + 右侧栏目名）/ 带下 1680×500 满幅图 / 右下来源脚注；白底，中国移动标准蓝 #0085D0 表示"工具已派"，墨 #0F2A3A 表示"人"。
