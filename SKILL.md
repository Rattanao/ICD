---
name: split-shed
description: "SPLIT SHED" / ICD — cuts one SHED NO. out of a whole-vessel job (input/ with CLIS clis_*.txt (775-wide PSKV file and 325-wide file), clis_*.xml CustomsContainerList, MMAN mman_*.txt/xml, MF.xls CARGO MANIFEST and cntrs.xls CONTAINER LIST FOR FEEDER) and writes the per-delivery set the way the port system prints it — 0332 -> LKB / THLKR (ESCO GATE 2, or TIFFA GATE 8), 0110 -> BMT / THBMT, 0302 -> SCT / THSCT. Checks REMARK is filled (LKR general BY TRAIN, DG / reefer BY TRUCK; BMT BY BARGE; SCT BY TRUCK) and that every file agrees. Output: output/clis_<code> (1).txt, clis_<code> (2).txt, clis_<code> (1).xml, mman-<code>.txt/.xml, mf-<code>.xls/.pdf, cntrs-<code>.xls/.pdf. Web: https://rattanao.github.io/ICD/ (repo Rattanao/ICD = this skill folder). Use whenever the user says "ICD", "แยก SHED", "แยก LKB", "แยก 0332 / 0110 / 0302", "ทำ clis lkb", "mf-lkb", "cntrs-lkb", "แยก BMT", "แยก SCT", "เติม REMARK / BY TRAIN", or points to a job folder with input/ holding clis/mman/MF/cntrs files and wants the per-shed files.
---

# SPLIT SHED (ICD)

Two tools, same rules — change both together:
- **Web** `index.html` (one SHED per Process; after Process a yellow box lists the other SHEDs found in the files with a button to split each; GitHub Pages https://rattanao.github.io/ICD/, repo https://github.com/Rattanao/ICD = this folder, logo `assets/hal-logo.png`). Runs in the browser; REMARK table with a select per container + button **เติม BY.. ตามกฎ**; GATE select (LKR only). Its .xls have the values in the system positions but no lines / colours.
- **Script** (Windows, needs Excel + `pip install xlrd pywin32 pymupdf`) — .xls/.pdf formatted exactly like the system:

```
python -X utf8 "<skill dir>/scripts/split_shed.py" "<job folder>" --shed 0332 [--gate 2|8] [--fill-remark] [--remark CNTR="BY TRUCK"] [--out <folder>]
```

Reads `<job>/input` (or `<job>`), writes `<job>/output`. Files are told apart by content, not name.
Reference job: `Downloads/14-ICD` (TS CHIBA 2625S), system examples kept in `output/_ตัวอย่างเดิม`.

| SHED | code | PlaceDelivery | REMARK rule | red note |
|---|---|---|---|---|
| 0332 | lkb | THLKR | general BY TRAIN · DG (CLASS / UN) or REEFER BY TRUCK | MF `LKB (ESCO GATE 2)` every page · CNTRS `(ESCO GATE 2)` under THLKR, above the header line (`--gate 8` -> TIFFA GATE 8) |
| 0110 | bmt | THBMT | BY BARGE | MF PORT OF DISCHARGE `LAEM CHABANG` + red `/ BMT` every page (confirmed by the user) |
| 0302 | sct | THSCT | BY TRUCK | MF PORT OF DISCHARGE `LAEM CHABANG` + red `/ SCT` (same as BMT) |

New sheds: add a row to `SHEDS` in the script and in index.html.

## REMARK (must not be empty)
- Read from CLIS: 775 col 263 (35 wide), 325 col 276-296 (21 wide), xml `<Remark>` (after `</TotalGrossWeightInfo>`). DG = 775 col 201-205 / xml `<UNDGNumber>`; reefer = size code `xxRx` / `<ReeferTemperature>`.
- Empty -> warn (script prints `!! REMARK empty` with the rule value; web shows red rows). Fill by the rule (`--fill-remark` / button) or per container (`--remark` / select). The chosen REMARK goes into all three CLIS files and is appended to the CNTRS REMARK (replacing a trailing BY ...). Filled from blank, the 0332 job gives files identical to the system example.

## Consistency check (every file tells the same story)
Containers in CLIS / MMAN / MF / CNTRS, B/L in MF vs MMAN, gross weight CLIS vs CNTRS, REMARK CLIS vs CNTRS. Script prints `CHECK: ทุกไฟล์ตรงกัน` or `!!` lines; web shows the box under the table. ReceivedControlNumber may be there or not.

## Rules (checked against the 0332 example)
- **CLIS 775 txt** (PSKV header + container lines, shed at col 61-64): header kept, only lines of the shed, last char = last-entry flag: every line `N`, the last `Y`. Output name `(2).txt`. Identical to the example.
- **CLIS 325 txt** (shed at col 299-302): only lines of the shed; the stamp at the end (`yyyymmddHHMMSS0`) = time of the run. Output `(1).txt`.
- **CLIS xml**: header kept, only `<GoodsShipment>` with `<ShedNumberReleasePort>` = shed, last one `<LastEntry>Y`. Identical to the example.
- **MMAN ReceivedControlNumber**: the MMAN input has a placeholder (`0------------CHBA`); when the CLIS has one (xml `<ReceivedControlNumber>` or 775 header col 14-30, e.g. `23691130100000005`) it goes into the MMAN txt header col 14-30 and xml; otherwise left as it is. Both MMAN outputs are byte-identical to the corrected system example.
- **MMAN txt -> mman-<code>.txt**: PSKV header kept; each B/L line (4460 wide, shed at col 51-54, sub-B/L like ...546A are B/L of their own) with its container lines; B/L line's last char = last-B/L flag: `N`, the last kept B/L `Y`; container lines unchanged.
- **MMAN xml -> mman-<code>.xml** (CustomsMasterSeaCargoManifest): `<GoodsShipment>` of the shed only; B/L-level `<LastEntry>` (before `<ContainerDetail>`) `N`, the last kept B/L `Y`; container `<LastEntry>` unchanged.
- **MF.xls -> mf-<code>.xls/.pdf**: B/L whose `1) SHED NO.` = shed; the shed / country / CARGO MOVEMENT / TAX ID notes removed and rows left empty dropped; LKB: vessel row gets `LKB (ESCO GATE 2) ` in col I on every page; BMT / SCT: PORT OF DISCHARGE cell becomes `LAEM CHABANG / BMT` (red `/ BMT` in the PDF); B/L dashed separators; the MF may have several PORT OF LOADING sections (e.g. BUSAN then HO CHI MINH CITY), each ending with its own PORT TOTAL: the kept B/L go page by page under their own section's header with that section's PORT TOTAL recomputed (GRAND TOTAL page shows the last kept section's POL); pages filled to the system page height (row heights: title 28.8, VESSEL / PORT 18, column header 17.4 / 15.6, text 17.4, blank 13.2, footer 19.8), a B/L is not split unless longer than a page; last page = GRAND TOTAL page; footer `PortOfDischarge: THLCH PlaceDelivery: <PlaceDelivery> RecvControlNo: ... Print Date : <now, BE year>`. Cells identical to the example except Print Date.
- **cntrs.xls -> cntrs-<code>.xls/.pdf**: `Port Of Delivery` = PlaceDelivery, the SHED NUMBER section only, items renumbered from 1, shed sub-total, Total Summary of that shed, As Agents, footer with PlaceDelivery, `Page n / N`; LKR: red `(ESCO GATE 2)` under THLKR, above the header line, in the PDF (row made taller, line moved down; .xls unchanged).

Report to the user: the lines the script prints (containers per file, REMARK, B/L list, totals, pages, CHECK) and send the output files.
