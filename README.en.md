# ShippingWorkbench（出货工作台）

A desktop tool that turns packing-list (SN) PDFs in many layouts into a fixed shipment notice, and prints pallet marks and material labels.

Authors: 禾蔡 (Hecai) × 小咕嘎 (Xiao Guga)
License: MIT (see [LICENSE](LICENSE))
中文说明见 [README.md](README.md)。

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
- `test_app5.py` is the regression test suite; running it in full requires your own SN samples and template files (see below), which are not included in this repository.
- The Excel/Word templates used for export/printing (`template.xlsx`, `pallet_template.xlsx`, `delivery_order_template.xlsx`, `release_pass_template.docx`) are the operator's own document layouts and are not published with the source. To use this yourself, supply your own templates and align them with the cell positions in the code.

## Server endpoint note (important)

The code presets the maintainer's public control endpoint (`PRESET_SERVER_HOST` / `PRESET_SERVER_DOMAIN`, used for licensing, updates, and device management). That is the maintainer's own server. **If you deploy or fork this, replace it with your own server address, or disable networking / use the emergency-unbind offline mode** — do not connect to the maintainer's server. The admin password is not in the code; it is set server-side by whoever deploys it.

## Notes

- Example SNs, part numbers, names, and printer names in this source have been anonymized to placeholder values.
- For detailed operation, see [说明书.md](说明书.md) (Chinese manual).
- Always manually verify SN, cartons, quantity, and pallets before exporting or printing; resolve yellow cells and calculation errors first.

## License

MIT © 2026 禾蔡 × 小咕嘎. See [LICENSE](LICENSE).
