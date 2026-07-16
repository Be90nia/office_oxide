# office_oxide Bug Report

> Bugs discovered while integrating office_oxide as the Excel backend for a
> production ERP service (~3000 files/day, mixed WPS/Excel .xlsx + legacy .xls).
>
> **Important**: Bug A below describes observed behavior only. We attempted a
> root-cause analysis but our initial guess was wrong — please treat the
> "Observed" sections as the source of truth and let us know what your code
> audit finds. Minimal reproducers and raw XML dumps are included.
>
> **Bug B** includes a source-level root cause we verified against
> `src/xlsx/worksheet.rs` and `src/convert_xlsx.rs`.

**Environment**

| Item | Value |
|---|---|
| office_oxide | **0.1.2** (Windows, locally compiled cp314 wheel) |
| openpyxl | 3.1.5 |
| Python | 3.14.5 |
| OS | Windows 11 |

We have **not yet tested** whether 0.1.6 (PyPI) or `main` exhibits the same
behavior — please advise if either bug is already addressed.

---

## Bug A — Non-ASCII text in openpyxl-written inline strings is dropped

### Summary

When office_oxide 0.1.2 reads an `.xlsx` file written by **`openpyxl`**
(`Workbook().save(...)`), cells whose text contains **non-ASCII characters**
(Chinese, Japanese, emoji, etc.) are either:

1. **Entirely missing** from the IR output — the cell vanishes from the row,
   or
2. **Partially truncated** — for a cell containing both ASCII and non-ASCII
   text (e.g. `"Glycerol 甘油"`), only the ASCII portion (`"Glycerol"`)
   survives; the non-ASCII portion is silently dropped.

Pure-ASCII cells in the same file are read correctly.

### Reproduction

```python
# pip install openpyxl office_oxide==0.1.2
import openpyxl
from office_oxide import Document

wb = openpyxl.Workbook()
ws = wb.active
ws['A1'] = '中文'              # pure non-ASCII
ws['A2'] = 'hello'             # pure ASCII
ws['A3'] = '甘油丙三醇'        # pure non-ASCII
ws['A4'] = 'Glycerol 甘油'     # mixed ASCII + non-ASCII
wb.save('non_ascii.xlsx')

doc = Document.open('non_ascii.xlsx')
ir = doc.to_ir()

for el in ir['sections'][0]['elements']:
    if el['type'] != 'table':
        continue
    print('total rows in IR table:', len(el['rows']))
    for ri, row in enumerate(el['rows']):
        ncells = len(row['cells'])
        print(f'-- IR row {ri} ({ncells} cells) --')
        for ci, c in enumerate(row['cells']):
            txt = ''.join(
                s.get('text', '')
                for p in c.get('content', [])
                for s in p.get('content', [])
                if s.get('type') == 'text'
            )
            print(f'  col {ci}: text={txt!r}')
doc.close()
```

### Expected vs Actual

```
Expected:
  total rows in IR table: 4
  -- IR row 0 (1 cells) --
    col 0: text='中文'
  -- IR row 1 (1 cells) --
    col 0: text='hello'
  -- IR row 2 (1 cells) --
    col 0: text='甘油丙三醇'
  -- IR row 3 (1 cells) --
    col 0: text='Glycerol 甘油'

Actual (office_oxide 0.1.2):
  total rows in IR table: 4
  -- IR row 0 (0 cells) --              ← cell vanished
  -- IR row 1 (1 cells) --
    col 0: text='hello'
  -- IR row 2 (0 cells) --              ← cell vanished
  -- IR row 3 (1 cells) --
    col 0: text='Glycerol'              ← " 甘油" portion dropped
```

`doc.plain_text()` corroborates: returns `'\nhello\n\nGlycerol'`.

### Raw XML Written by openpyxl

Dumping the xlsx that openpyxl produced:

```xml
<!-- xl/worksheets/sheet1.xml -->
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ...
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>&#20013;&#25991;</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>hello</t></is></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>&#29976;&#27833;&#19993;&#19977;&#37291;</t></is></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>Glycerol &#29976;&#27833;</t></is></c></row>
  </sheetData>
  ...
</worksheet>
```

**Key observation**: openpyxl encodes non-ASCII characters as **XML numeric
character references** (`&#20013;` for `中`, `&#29976;` for `甘`, etc.).
ASCII characters are written as literal bytes. There is **no
`xl/sharedStrings.xml`** in this file — openpyxl uses inline strings
(`<c t="inlineStr"><is><t>...</t></is></c>`) for short strings.

### What We Suspect (but did not verify)

The pattern is consistent with the inline-string parser at
`src/xlsx/worksheet.rs:parse_inline_string_fast` (L566-587) failing to
unescape XML numeric character references `&#NNNNN;` on the `<t>` text
content path. The text reader at `src/core/xml.rs:read_text_content_fast`
(L290-314) does call `unescape_text` which in turn invokes
`quick_xml::escape::unescape`, so on paper this *should* work — but the
observed behavior says otherwise.

We did **not** narrow down whether:

- The text event is split by quick-xml around the `&#NNNNN;` sequence in a
  way the current `text.push_str(&unescape_text(&e)?)` loop misses, or
- `unescape_text` succeeds but the result is being truncated/overwritten
  downstream by `parse_inline_string_fast`, or
- Something about the `inlineStr` cell type dispatch in `parse_cell_fast`
  (around L520-533) discards the cell entirely when the parsed text comes
  back empty/short.

Please audit — we have the source pinned at commit `e98f9ed` if it helps.

### Workaround We Use

Bypass office_oxide for any file known to be openpyxl-generated (and
generally for any path where non-ASCII inline-string loss is unacceptable):

```python
import openpyxl  # 合并 xlsx 由 openpyxl 生成，office_oxide 不兼容，只能原生读
wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
```

For unit tests, monkeypatch the adapter to swap in openpyxl:

```python
monkeypatch.setattr("common.excel_adapter.load_workbook",
                    lambda p, **k: openpyxl.load_workbook(p, data_only=True))
```

### Notes

- openpyxl emits `&#NNNNN;` references by design (avoids encoding pitfalls
  on non-UTF-8-safe XML stacks). This is **valid OOXML** and other readers
  (Excel, WPS, `openpyxl` itself) decode it correctly.
- Real-world `.xlsx` files saved by Excel/WPS do not trigger this bug —
  they either use the shared-strings table or write non-ASCII as literal
  UTF-8 bytes inside `<t>`. The bug is specific to the inline-string +
  numeric-character-reference combination that openpyxl produces.

---

## Bug B — IR drops leading empty cells, causing row data to shift left

### Summary

When a worksheet row has **leading empty cells** (column A is empty and the
first non-empty cell is in column B or later), the IR output omits the
leading empty positions. All subsequent cells in that row appear at lower
indices than their actual column — **the row appears left-shifted**.

This breaks any downstream code that indexes cells by column position.

### Reproduction

Construct an xlsx where row 1 has data only in columns B and C (A1 is
empty). Real Excel/WPS both write rows this way when leading cells are
empty — the `<c r="A1">` element is omitted entirely from the XML, which
is legal OOXML.

```xml
<!-- xl/worksheets/sheet1.xml -->
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="B1"><v>42</v></c>
      <c r="C1"><v>99</v></c>
    </row>
  </sheetData>
</worksheet>
```

(Wrap with the standard `[Content_Types].xml` + `xl/workbook.xml` to form a
valid xlsx; or save a one-row sheet from Excel with A1 left empty.)

```python
from office_oxide import Document
doc = Document.open("leading_empty.xlsx")
ir = doc.to_ir()
row = ir["sections"][0]["elements"][0]["rows"][0]
print([c.get("content") for c in row["cells"]])
```

### Expected vs Actual

```
Expected (column-position aligned):
  [None, 42, 99]          # cells[0]=A1 (empty), cells[1]=B1=42, cells[2]=C1=99

Actual:
  [42, 99]                # B1 landed at index 0, C1 at index 1 — left-shifted
```

### Root Cause (source-verified)

`src/xlsx/worksheet.rs:parse_row_fast` (L428-457) appends cells to the row's
`cells: Vec<Cell>` in **document order** — it does not consult the `r`
attribute (e.g. `r="B1"`) to insert positional padding for missing columns:

```rust
// worksheet.rs:435-447 (simplified)
let mut cells = Vec::new();
loop {
    match reader.read_event()? {
        Event::Start(ref e) if e.local_name().as_ref() == b"c" => {
            cells.push(parse_cell_fast(reader, e)?);  // pushed in order, no alignment
        }
        Event::Empty(ref e) if e.local_name().as_ref() == b"c" => {
            cells.push(parse_empty_cell(e)?);
        }
        // ...
    }
}
Ok(Row { index, cells })  // cells are in XML order, not column order
```

The cell *does* parse its `r` attribute into `Cell::reference`
(`parse_cell_fast` L464 and `parse_empty_cell` L484 — both call
`CellRef::parse`), but `convert_xlsx::xlsx_to_ir` (L33-57) iterates
`for cell in &row.cells` and pushes them sequentially into the IR row
without consulting `cell.reference.col`. The only post-processing is
trimming **trailing** empties:

```rust
// convert_xlsx.rs:53-56
// Drop trailing empty cells.
while cells.last().is_some_and(|cd| cd.text.is_empty()) {
    cells.pop();
}
```

So: a missing leading `<c r="A1">` (which OOXML allows — empty cells may be
omitted) leaves a hole at position 0 that is never back-filled.

### Impact

Any consumer that reads the IR row as a positional array (the natural
interpretation) gets silently misaligned data. In our service this caused
**CAS numbers to appear in the "ingredient name" column** for any row whose
first column was empty — corrupting records before detection.

### Suggested Fix

Two reasonable options:

1. **Fix in `parse_row_fast`** (preferred): use the first cell's
   `reference.col` to compute the starting offset, then either pad `cells`
   with empties up to that offset, or return a `Vec<Option<Cell>>` indexed
   by column. This keeps alignment knowledge at the source.
2. **Fix in `convert_xlsx::xlsx_to_ir`**: when iterating `row.cells`,
   consult `cell.reference.col` and insert padding
   `CellData { text: empty, .. }` for any gap.

Either way, `CellRef::parse` already does the column-letter-to-index work
(`src/xlsx/cell.rs:24`); the fix is mostly threading the result into the
row's index logic.

### Workaround We Use

Two layers:

1. **Fast path bypass** — `common/excel_adapter._get_xml_all_sheets` reads
   the worksheet XML directly with a regex that captures `<c r="B1">` and
   aligns by column index. This is our primary path for `.xlsx` (50-100x
   faster than the IR path AND avoids this bug).
2. **Business-rule self-healing** — `formula_parser._parse_row` detects the
   shift by validating the CAS-number column against a regex; if it doesn't
   match, it scans the row for the first valid CAS and computes
   `found_shift = cas_index - expected_col`, then offsets all column
   lookups.

```python
# formula_parser.py (simplified)
raw_cas = cells[cas_col]
if raw_cas and not _is_valid_cas(raw_cas):
    for i, val in enumerate(cells):
        if val and _is_valid_cas(val):
            found_shift = i - cas_col
            effective_map = {k: v + found_shift for k, v in col_map.items()}
            break
```

---

## Non-Issues (verified, not bugs)

For completeness, two behaviors we initially suspected but confirmed are
**not** office_oxide bugs:

1. **Literal `&#10;` strings appearing in cell values from real Excel
   files** — we initially attributed this to office_oxide's IR
   serialization. Source audit proved impossible: `to_ir()` goes through
   `serde_json::to_string` → Python `json.loads` (`src/python.rs:107-114`),
   and serde_json cannot turn a `\n` into a literal `&#10;` substring. Real
   cause: the **source data itself contains literal `&#10;`** (HTML scraped
   into cells, copy-pasted from web pages where `&#10;` was an HTML entity
   that never got decoded). This is a data-hygiene issue on our side.

2. **Date columns returning Excel serial numbers instead of `datetime`** —
   by design. office_oxide returns the raw `<v>` value and (since 0.1.4,
   commit `fb54982`) exposes `data_type`/`number_format` on the cell so
   callers can do the conversion themselves. This is a low-level API
   choice, not a bug.

---

## Open Questions for Maintainers

1. Is Bug A reproducible on `main` / 0.1.6? We tested only 0.1.2.
2. If Bug A is reproducible: is the failure in `parse_inline_string_fast`,
   `read_text_content_fast`, or `quick_xml::escape::unescape`? Our source
   read suggests it *should* work, but observed behavior says otherwise.
3. For Bug B: any preference between fixing in `parse_row_fast` (Row model
   carries alignment) vs `convert_xlsx::xlsx_to_ir` (IR consumer aligns)?

Happy to open these as separate GitHub issues, or submit PRs if you can
point at the preferred fix location.
