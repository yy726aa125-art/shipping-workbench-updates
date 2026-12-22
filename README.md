# 出货工作台（ShippingWorkbench）

把各种版式的装箱单（SN）PDF 变成固定的出货通知书，并打印板唛、物料标签的桌面工具。

作者：禾蔡 × 小咕嘎 · 开源协议：MIT（见 [LICENSE](LICENSE)） · English: [README.en.md](README.en.md)

![开机画面](assets/splash.png)

![主页](assets/home.png)

## 它解决什么问题

成品仓每天收到各种版式的装箱单 PDF，要人工抄箱数、数量、净重、毛重、板数到出货通知书，还要逐张打板唛。版式一变就容易抄错，单据本身算错也难发现。出货工作台把这件事自动化：拖入 PDF → 识别版式 → 独立复算 → 导出固定模板通知书 / 打印标签。算不了的留空标黄，单据算错的明确指出，不盲目跟从、不猜、不分摊。

## 功能全景

| 模块 | 做什么 |
|---|---|
| 出货通知书计算 | 多 SN 拖入/多选/文件夹导入，自动识别版式，独立复算箱数/数量/净重/毛重/板数；净重只按箱数×单箱净重、毛重只按板数×一板毛重；与单上 TTL 对账，差额明确报出 |
| 通知书导出 | 固定模板 Excel，公式藏在单元格里（点行在 fx 栏可见），带缓存值手机预览不空白；导出弹窗选填送货单号/封条/车别/运抵国/指运港/备注，没填留空 |
| 板唛打印 | PALLET MARK 原文逐字打印，止于 P/NO 板段之前，不串重量/邻列；P/NO 重量标签 QTY/N.W/G.W/MEAS/SN；多板逐张，整页统一缩放不溢出不截断 |
| 物料打印 | -Q/-W/-W1/-W2 等物料 SN 独立系统：PLT Mark 三行标签 + 只打毛重的重量标签；物料 SN 误入板唛系统会弹窗并跳转 |
| 批量打印 | 多个 SN 一次排队，物料与正常板唛分开计数、各按保存格式；打印确认弹窗默认停「否」防误打 |
| 通用打印 | PDF/Word/Excel/图片静默打印，Outlook 式左设置右大预览，可拖邮箱附件（先下载保存）；份数/页码/方向/纸张/缩放/单双面 |
| 打印队列 | 任务列表、暂停/继续/取消/重打，打印机状态与打印进度（估算会标注） |
| 送货单 + 放行条 | 独立入口、独立选填组，按模板生成，不点不生成，不与通知书导出耦合 |
| 版式学习 | 认不出的版式显示黄色手填行；教一次记住结构指纹，下次同版式自动认；保存的修改按 SN 沿用 |
| 学习手册 | 通知书/板唛/物料/批量四套图文手册，红框编号对应步骤 |
| 联网（可选） | 在线状态、检查更新、软件内下载更新（校验大小/哈希、失败回滚）、反馈窗口 |
| 远程锁定与设备管理（可选） | 服务器控制全局锁定/解锁、单台设备锁定（备注名、最后在线、锁定原因、到期自动解锁、新设备提醒、操作记录）；离线宽限可设无限期 |
| 紧急解绑/重绑 | 高级设置输管理密码一键切断服务器，变离线正常版永不锁（收不到更新、反馈发不出）；重绑恢复更新与反馈；状态同步到控制页 |

### 板唛打印（示例已打码）

![板唛打印](assets/pallet-print.png)

### 通用打印（预览已打码）

![通用打印](assets/general-print.png)

### 打印队列（打印机名已打码）

![打印队列](assets/print-queue.png)

### 学习手册

![学习手册](assets/learning-manual.png)

### 更新日志

![更新日志](assets/changelog.png)

### 远程锁定画面（模拟）

![锁定画面](assets/locked.png)

## 工作流程

```mermaid
flowchart LR
    A[拖入 SN PDF] --> B[识别版式<br/>结构指纹]
    B --> C{认得出?}
    C -- 是 --> D[独立复算<br/>箱数/数量/净重/毛重/板数]
    C -- 否 --> E[黄色手填行<br/>教一次记住]
    E --> D
    D --> F{与单上 TTL 一致?}
    F -- 不一致 --> G[明确报差额<br/>不盲目跟从]
    F -- 一致 --> H[导出通知书 Excel]
    D --> I[板唛/物料/批量打印]
    D --> J[送货单+放行条]
```

## 架构

```mermaid
flowchart TB
    subgraph 桌面端
        UI[app5.py 主程序<br/>界面/计算/导出/打印]
        PARSER[app4.py<br/>装箱单 PDF 解析]
        PRINT[原生 GDI 打印<br/>pywin32 选定打印机]
        LOCAL[本机设置/版式记忆/保存修改]
        UI --> PARSER
        UI --> PRINT
        UI --> LOCAL
    end
    subgraph 服务器可选
        SRV[控制服务<br/>license.json / version.json]
        DEV[设备管理/绑定状态]
        CTRL[控制页 /control]
        CTRL --> SRV
        CTRL --> DEV
    end
    UI -. 联网时 .-> SRV
    UI -. 登记/查状态 .-> DEV
```

- `app5.py`：主程序，Tkinter 液态玻璃浅色界面，计算、导出、全部打印系统、联网与授权。
- `app4.py`：装箱单 PDF 解析器，坐标提取 PALLET MARK 与 P/NO 段。
- `test_app5.py`：回归测试（300+ 项）；完整运行需自备 SN 样本与模板，本仓库不附带。
- 模板（`template.xlsx`、`pallet_template.xlsx`、`delivery_order_template.xlsx`、`release_pass_template.docx`）是使用方自己的单据版式，未随源码发布；自行使用请换自己的模板并按代码填格位置对齐。

## 运行方式

需要 Python 3.11+（Windows 为主，打印走原生 GDI/pywin32）。

```bash
pip install openpyxl pypdf pywin32
python app5.py
```

## 计算法则（硬规矩）

- 净重只能箱数 × 单箱净重，绝不能从板数算；毛重只能板数 × 一板毛重。
- 独立复算与单上 TTL 对账；SN 有计算错误一定要指出来。
- 算不了留空标黄、记住版式，不猜不分摊。
- 板唛打原文，一个字不能少，止于 P/NO、P/N 板段之前。
- 没板唛信息明确提示并拦打印/导出，不拼假标签。

## 服务器地址说明（重要）

代码里预置了维护方的公开控制端点（`PRESET_SERVER_HOST` / `PRESET_SERVER_DOMAIN`，用于授权、更新、设备管理）。这是维护方自己的服务器，**自行部署/二次开发请替换为你自己的服务器地址，或关闭联网/使用紧急解绑离线模式**，不要直接连维护方服务器。管理口令不在代码里，由部署方在服务器端设置。源码公开后锁定逻辑可被改掉，远程锁定只对官方构建有效，不夸大防破解能力。

## 说明

- 本仓库源码与截图中的 SN、产品编号、姓名、打印机名、公司信息等已脱敏/打码为占位。
- 详细操作见 [说明书.md](说明书.md)。
- 导出、打印前请人工核对 SN、箱数、数量和板数；黄色格和计算错误先处理。

## License

MIT © 2026 禾蔡 × 小咕嘎。详见 [LICENSE](LICENSE)。

---

# ShippingWorkbench (English summary)

A desktop tool that turns packing-list (SN) PDFs in many layouts into a fixed shipment notice, and prints pallet marks and material labels. Full English version: [README.en.md](README.en.md)

- **Shipment notice**: drag in SN PDFs, layouts recognized automatically, cartons/quantity/net/gross/pallets recalculated independently (net only from cartons, gross only from pallets); source errors flagged, never copied blindly; fixed-template Excel export with formulas in cells.
- **Printing**: pallet-mark verbatim labels, material labels, batch printing, general silent printing (PDF/Word/Excel/images) with Outlook-style preview, print queue and progress.
- **Documents**: delivery order + release pass as independent entries; optional fields stay blank.
- **Layout learning**: unrecognized layouts show a yellow hand-fill row; teach once, remembered by structure fingerprint.
- **Optional networking**: update check and in-app update with verification/rollback, feedback window, remote lock and per-device management, emergency unbind/rebind to a fully offline mode.

Run: Python 3.11+, `pip install openpyxl pypdf pywin32`, then `python app5.py`. Templates and SN samples are the operator's own and are not included. Replace the preset server endpoint with your own when deploying.

MIT © 2026 禾蔡 × 小咕嘎. See [LICENSE](LICENSE).
