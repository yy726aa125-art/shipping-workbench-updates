# ShippingWorkbench（出货工作台）

A desktop tool that turns packing-list (SN) PDFs in many layouts into a fixed shipment notice, and prints pallet marks and material labels.

Authors: 禾蔡 (Hecai) × 小咕嘎 (Xiao Guga) · License: MIT (see [LICENSE](LICENSE)) · 中文版: [README.md](README.md)

![Splash](assets/splash.png)

![Home](assets/home.png)

## The problem it solves

A finished-goods warehouse receives packing-list PDFs in many layouts every day. Cartons, quantity, net/gross weight and pallets are copied by hand into a shipment notice, and pallet labels are printed one by one. Layout changes cause copying errors, and errors in the source document itself are hard to spot. ShippingWorkbench automates this: drag in PDFs → recognize layout → recalculate independently → export the fixed-template notice / print labels. Anything that cannot be computed stays blank and yellow; source errors are flagged explicitly — never copied blindly, guessed, or allocated.

## Feature tour

| Module | What it does |
|---|---|
| Shipment notice calculation | Drag/multi-select/folder import of SN PDFs, automatic layout recognition, independent recalculation of cartons/quantity/net/gross/pallets; net weight only from cartons × per-carton net, gross only from pallets × per-pallet gross; reconciled against the document TTL with differences reported |
| Notice export | Fixed-template Excel, formulas stored in cells (visible in the fx bar), cached values so phone previews are not blank; optional header fields stay blank when unfilled |
| Pallet-mark printing | PALLET MARK text verbatim, stopping before the P/NO pallet section; P/NO weight labels QTY/N.W/G.W/MEAS/SN; one page per pallet, uniform whole-page scaling, no overflow or truncation |
| Material printing | Separate system for material SNs (-Q/-W/-W1/-W2, etc.): three-line PLT Mark labels plus gross-weight-only labels; a material SN in the normal system pops up and jumps to material printing |
| Batch printing | Queue many SNs at once; material and normal labels counted separately, each with its saved format; print confirmation defaults to "No" |
| General printing | Silent printing of PDF/Word/Excel/images, Outlook-style settings-left/preview-right, mailbox attachments via drag-in (download first); copies/page range/orientation/paper/scale/duplex |
| Print queue | Job list, pause/resume/cancel/reprint, printer status and progress (estimates are marked) |
| Delivery order + release pass | Independent entries with independent optional fields, generated from templates, never coupled into notice export |
| Layout learning | Unrecognized layouts show a yellow hand-fill row; teach once and the structure fingerprint is remembered; saved edits persist per SN |
| Learning manuals | Illustrated manuals for notice/pallet/material/batch, red numbered boxes matching steps |
| Networking (optional) | Online status, update check, in-app update download with size/hash verification and rollback, feedback window |
| Remote lock & devices (optional) | Server-controlled global lock/unlock and per-device lock (remark name, last online, lock reason, auto-unlock on expiry, new-device alert, operation log); offline grace can be unlimited |
| Emergency unbind/rebind | Advanced settings + admin password cuts the server connection into a fully offline mode that never locks (no updates, feedback cannot send); rebind restores updates/feedback; status syncs to the control page |

### Pallet-mark printing (example redacted)

![Pallet printing](assets/pallet-print.png)

### General printing (preview redacted)

![General printing](assets/general-print.png)

### Print queue (printer name redacted)

![Print queue](assets/print-queue.png)

### Learning manual

![Learning manual](assets/learning-manual.png)

### Changelog

![Changelog](assets/changelog.png)

### Remote lock screen (simulated)

![Locked screen](assets/locked.png)

## Workflow

```mermaid
flowchart LR
    A[Drag in SN PDFs] --> B[Recognize layout<br/>structure fingerprint]
    B --> C{Recognized?}
    C -- Yes --> D[Recalculate independently<br/>cartons/qty/net/gross/pallets]
    C -- No --> E[Yellow hand-fill row<br/>teach once, remembered]
    E --> D
    D --> F{Matches document TTL?}
    F -- No --> G[Report the difference<br/>never copy blindly]
    F -- Yes --> H[Export notice Excel]
    D --> I[Pallet/material/batch printing]
    D --> J[Delivery order + release pass]
```

## Architecture

```mermaid
flowchart TB
    subgraph Desktop
        UI[app5.py main program<br/>UI/calculation/export/printing]
        PARSER[app4.py<br/>packing-list PDF parser]
        PRINT[Native GDI printing<br/>pywin32, selected printer]
        LOCAL[Local settings/layout memory/saved edits]
        UI --> PARSER
        UI --> PRINT
        UI --> LOCAL
    end
    subgraph Server optional
        SRV[Control service<br/>license.json / version.json]
        DEV[Device management/bind status]
        CTRL[Control page /control]
        CTRL --> SRV
        CTRL --> DEV
    end
    UI -. when online .-> SRV
    UI -. register/status .-> DEV
```

- `app5.py`: main program — Tkinter liquid-glass light UI, calculation, export, all printing systems, networking and licensing.
- `app4.py`: packing-list PDF parser, coordinate extraction of PALLET MARK and P/NO sections.
- `test_app5.py`: regression tests (300+ cases); running in full requires your own SN samples and templates, not included here.
- Templates (`template.xlsx`, `pallet_template.xlsx`, `delivery_order_template.xlsx`, `release_pass_template.docx`) are the operator's own document layouts and are not published; supply your own and align with the cell positions in code.

## Running

Requires Python 3.11+ (Windows-first; printing uses native GDI/pywin32).

```bash
pip install openpyxl pypdf pywin32
python app5.py
```

## Calculation rules (hard rules)

- Net weight only from cartons × per-carton net weight, never from pallets; gross weight only from pallets × per-pallet gross weight.
- Independent recalculation reconciled against the document TTL; source calculation errors are always flagged.
- Uncomputable stays blank/yellow with the layout remembered — no guessing, no allocation.
- Pallet marks print verbatim, complete, stopping before the P/NO / P/N pallet section.
- No pallet-mark information means an explicit notice and blocked print/export — no fabricated labels.

## Server endpoint note (important)

The code presets the maintainer's public control endpoint (`PRESET_SERVER_HOST` / `PRESET_SERVER_DOMAIN`, for licensing, updates, and device management). That is the maintainer's own server. **If you deploy or fork this, replace it with your own server address, or disable networking / use the emergency-unbind offline mode** — do not connect to the maintainer's server. The admin password is not in the code; it is set server-side by whoever deploys it. With the source public, lock logic can be modified away; remote locking only applies to official builds and is not oversold as anti-crack protection.

## Notes

- Example SNs, part numbers, names, printer names, and company information in this source and screenshots have been anonymized/redacted to placeholders.
- Detailed operation: [说明书.md](说明书.md) (Chinese manual).
- Always manually verify SN, cartons, quantity, and pallets before exporting or printing; resolve yellow cells and calculation errors first.

## License

MIT © 2026 禾蔡 × 小咕嘎. See [LICENSE](LICENSE).
