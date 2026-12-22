# 出货工作台（ShippingWorkbench）

把各种版式的装箱单（SN）PDF 变成固定的出货通知书，并打印板唛、物料标签的桌面工具。

作者：禾蔡 × 小咕嘎
开源协议：MIT（见 [LICENSE](LICENSE)）

## 功能

- **出货通知书**：拖入一个或多个 SN 的 PDF，自动识别版式、独立复算箱数/数量/净重/毛重/板数（净重只按箱数×单箱净重、毛重只按板数×一板毛重），单据本身算错会明确指出、不盲目跟从；按固定模板导出 Excel，公式藏在单元格里。
- **板唛打印**：PALLET MARK 原文逐字打印（止于 P/NO 板段之前），P/NO 重量标签（QTY/N.W/G.W/MEAS/SN），多板逐张出，字号整页统一缩放不溢出。
- **物料打印**：-Q/-W/-W1/-W2 等物料 SN 独立系统，PLT Mark 三行标签 + 只打毛重的重量标签。
- **批量打印**：多个 SN 一次排队打，物料与正常板唛分开计数、各按保存格式。
- **通用打印**：PDF/Word/Excel/图片静默打印，Outlook 式左设置右大预览，打印队列与进度。
- **送货单 + 放行条**：独立入口，按模板生成，选填字段留空不编造。
- **版式学习**：认不出的版式显示黄色手填行，教一次记住结构指纹，下次同版式自动认。
- **联网与授权（可选）**：检查更新、软件内更新、反馈窗口、远程锁定/设备管理、高级设置紧急解绑/重绑。

## 运行方式

需要 Python 3.11+（Windows 为主，打印走原生 GDI/pywin32）。

```bash
pip install openpyxl pypdf pywin32
python app5.py
```

- `app5.py` 是主程序（界面、计算、导出、打印），`app4.py` 是装箱单 PDF 解析器。
- `test_app5.py` 是回归测试；完整运行需要自备 SN 样本与模板文件（见下），本仓库不附带。
- 导出/打印用到的 Excel/Word 模板（`template.xlsx`、`pallet_template.xlsx`、`delivery_order_template.xlsx`、`release_pass_template.docx`）是使用方自己的单据版式，未随源码发布；自行使用请换成自己的模板并按代码里的填格位置对齐。

## 服务器地址说明（重要）

代码里预置了维护方的公开控制端点（`PRESET_SERVER_HOST` / `PRESET_SERVER_DOMAIN`，用于授权、更新、设备管理）。这是维护方自己的服务器，**自行部署/二次开发请替换为你自己的服务器地址，或关闭联网/使用紧急解绑的离线模式**，不要直接连维护方服务器。管理口令不在代码里，由部署方在服务器端设置。

## 说明

- 本仓库源码中的 SN、产品编号、姓名、打印机名等示例已脱敏为占位值。
- 详细操作见 [说明书.md](说明书.md)。
- 导出、打印前请人工核对 SN、箱数、数量和板数；黄色格和计算错误先处理。

## License

MIT © 2026 禾蔡 × 小咕嘎。详见 [LICENSE](LICENSE)。

---

# ShippingWorkbench (English)

A desktop tool that turns packing-list (SN) PDFs in many layouts into a fixed shipment notice, and prints pallet marks and material labels.

Authors: 禾蔡 (Hecai) × 小咕嘎 (Xiao Guga)
License: MIT (see [LICENSE](LICENSE))
Full English version: [README.en.md](README.en.md)

## Features

- **Shipment notice**: drag in one or more SN PDFs; layouts are recognized automatically and cartons / quantity / net weight / gross weight / pallets are recalculated independently (net weight only from cartons × per-carton net weight, gross weight only from pallets × per-pallet gross weight). Errors in the source document are flagged explicitly instead of being copied. Exports to Excel using a fixed template, with formulas stored in the cells.
- **Pallet-mark printing**: prints the PALLET MARK text verbatim (stopping before the P/NO pallet section) plus P/NO weight labels (QTY / N.W / G.W / MEAS / SN), one page per pallet, with uniform whole-page font scaling so nothing overflows.
- **Material printing**: a separate system for material SNs (-Q / -W / -W1 / -W2, etc.), with three-line PLT Mark labels and gross-weight-only weight labels.
- **Batch printing**: queue many SNs at once; material and normal pallet labels are counted separately and each uses its saved format.
- **General printing**: silent printing of PDF / Word / Excel / images, Outlook-style layout (settings on the left, large preview on the right), print queue and progress.
- **Delivery order + release pass**: independent entries generated from templates; optional fields stay blank when not filled — nothing is fabricated.
- **Layout learning**: unrecognized layouts show a yellow hand-fill row; teach it once and the structure fingerprint is remembered for next time.
- **Networking & licensing (optional)**: update check, in-app update, feedback window, remote lock / device management, and emergency unbind / rebind in advanced settings.

## Running

Requires Python 3.11+ (Windows-first; printing uses native GDI / pywin32).

```bash
pip install openpyxl pypdf pywin32
python app5.py
```

- `app5.py` is the main program (UI, calculation, export, printing); `app4.py` is the packing-list PDF parser.
- `test_app5.py` is the regression test suite; running it in full requires your own SN samples and template files, which are not included in this repository.
- The Excel/Word templates used for export/printing (`template.xlsx`, `pallet_template.xlsx`, `delivery_order_template.xlsx`, `release_pass_template.docx`) are the operator's own document layouts and are not published with the source. To use this yourself, supply your own templates and align them with the cell positions in the code.

## Server endpoint note (important)

The code presets the maintainer's public control endpoint (`PRESET_SERVER_HOST` / `PRESET_SERVER_DOMAIN`, used for licensing, updates, and device management). That is the maintainer's own server. **If you deploy or fork this, replace it with your own server address, or disable networking / use the emergency-unbind offline mode** — do not connect to the maintainer's server. The admin password is not in the code; it is set server-side by whoever deploys it.

## Notes

- Example SNs, part numbers, names, and printer names in this source have been anonymized to placeholder values.
- For detailed operation, see [说明书.md](说明书.md) (Chinese manual).
- Always manually verify SN, cartons, quantity, and pallets before exporting or printing; resolve yellow cells and calculation errors first.

## License

MIT © 2026 禾蔡 × 小咕嘎. See [LICENSE](LICENSE).
