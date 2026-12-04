# Daubee User Guide

Daubee checks that the *units of measure* in your Excel and Google Sheets
formulas are used consistently — the way spell-check catches typos, Daubee catches errors
like adding euros to dollars, or adding meters to seconds. You tell
it the unit a cell represents (`kg`, `USD`, `meters/second`, ...), and
Daubee tracks that unit through every formula that touches it, flagging the
formulas where there's unit inconsistency.

Daubee works much the same way in both programs. This guide describes it as it
appears in Excel; notes marked **In Google Sheets** say where Sheets differs,
and [Daubee in Google Sheets](#daubee-in-google-sheets) covers getting started
there and everything particular to it.

## Contents

- [Opening the pane](#opening-the-pane)
- [Daubee in Google Sheets](#daubee-in-google-sheets)
- [Annotating a cell with a unit](#annotating-a-cell-with-a-unit)
- [Writing a unit formula](#writing-a-unit-formula)
- [Browsing available units](#browsing-available-units)
- [Infer Units](#infer-units)
- [Automation](#automation)
- [Check Units](#check-units)
- [References to other sheets](#references-to-other-sheets)
- [Synthesizing units for CONVERT](#synthesizing-units-for-convert)
- [Reading the borders](#reading-the-borders)
- [Errors for selection](#errors-for-selection)
- [Consolidate](#consolidate)
- [Assert](#assert)
- [WITHUNIT](#withunit)
- [Unit conversions](#unit-conversions)
- [Currencies](#currencies)
- [Settings](#settings)
- [Unit dictionaries](#unit-dictionaries)
- [Audit report](#audit-report)
- [Tips](#tips)
- [Function guide](#function-guide)

## Opening the pane

Daubee adds its own **Daubee** tab to the Excel ribbon. Click **Show
pane** to open the task pane; it stays open alongside your worksheet like
any other Excel add-in pane. The pane itself is split into two parts: a
scrollable upper section with your annotation controls, and a fixed
status area at the bottom that shows the result of your last action. When it
holds a message, the **×** at its right clears it.

## Daubee in Google Sheets

### Installing and opening

Install Daubee from the Google Workspace Marketplace *(link to come)*. Then, in
a spreadsheet, choose **Extensions > Daubee > Open**. A sidebar opens
with the same controls as Excel's task pane, and "the pane" in this guide means
that sidebar. **Settings...**, **Unit dictionaries...**, **Audit report...**
and **About** (the version you're running) are in the same menu.

Daubee asks for permission to view and manage the spreadsheets you use it in,
and to show its sidebar and dialogs. It doesn't ask for access to your other
files.

### Where your annotations are kept

Daubee saves a spreadsheet's annotations, settings and dictionaries in a hidden
sheet named **Daubee data**. Leave it as it is: deleting or editing it loses
them.

**Duplicating a sheet** gives the copy its own annotations, errors and
assertions, as long as it still has the name Sheets gave it, such as `Copy of
Sales`, when Daubee first sees it. Rename it only after Daubee has said it
copied the annotations. A copy made while the sidebar is closed gets the
annotations the original has when you next open Daubee. Daubee recognizes only
the English form of the name; otherwise the copy has the borders but no
annotations.

### What to expect

- **A short delay.** Each action may take a few seconds, since the sidebar works
  with your spreadsheet through Google's servers. Google doesn't tell the
  sidebar when you select or edit cells, so its lists and borders catch up a
  moment later.
- **Edits.** As in Excel, editing a cell that has an error clears the error, and
  emptying a cell removes that cell's own annotation. Edits made while the
  sidebar is closed are applied when you next open it (the latest 100).
- **Pasted borders.** Copying cells copies their borders, Daubee's included, and
  Daubee can't remove them. Paste values only (**Ctrl+Shift+V**) to leave them
  behind, use [Copy units and Paste units](#annotating-a-cell-with-a-unit) to
  carry annotations, and clear stray borders with Sheets' own border menu.
- **Number formats.** When Daubee removes a format it added, **Format >
  Number** may show no format as selected; the cell behaves normally. A format
  showing a unit can also upset a function that reads a number as text: for
  example, `=DECIMAL(A1, 2)` fails if `A1` displays as `101.00 "kilogram"`.
  Remove the format from such a cell.

### WITHUNIT and CONVERTUNIT

In Google Sheets, [WITHUNIT](#withunit) and [CONVERTUNIT](#convertunit) are
*named functions*, which you add to each spreadsheet that uses them. The easiest
way is to choose **Data > Named functions > Import function** and then choose
[Daubee's functions
spreadsheet](https://docs.google.com/spreadsheets/d/1lkd2nCH6Q0nj9kQolKo_bWaPqxRRj0-IDf9EVT49EAo/edit),
or paste its address. To add them by hand:

| Name | Arguments | Formula |
| --- | --- | --- |
| `WITHUNIT` | `value`, `unit` | `=value` |
| `CONVERTUNIT` | `value`, `from_unit`, `to_unit` | `=CONVERT(WITHUNIT(value, from_unit), from_unit, to_unit)` |

### Features only in Excel

- Annotations that follow table columns or spill ranges, and formulas that use
  table references such as `Table1[Weight]`. In Sheets, annotate fixed ranges,
  whole columns or whole rows.
- The [Currencies data type](#the-currencies-data-type).

### Formulas that differ

Daubee reports a formula that Google Sheets itself can't work out:

- **Functions Sheets doesn't have**, such as `AGGREGATE`, `DROP`, `TAKE`,
  `GROUPBY`, `PIVOTBY`, `SORTBY`, `TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER`,
  `REGEXTEST`, `IMPORTCSV` and `STOCKHISTORY`.
- **Different arguments.** Sheets' `FILTER` has no "if empty" argument,
  `RANDARRAY` takes only rows and columns, and `SORT` needs `TRUE` or `FALSE`
  after each sort column.
- **`CONVERT` codes Sheets rejects:** use `LTON` for `uk_ton`, `ang2` for
  `ang^2`, `m/h` for `m/hr`, and `m/s` for `m/sec`. You can still annotate
  cells with those units.

Sheets doesn't tell Daubee which cells a formula's results fill when a formula
such as `ARRAYFORMULA`, `FILTER`, `SORT` or `UNIQUE` gives several values.
Daubee works that out from the formula and, especially for `ARRAYFORMULA`, from
the cells around it, so keep unrelated values clear of the cells next to such
results.

Open-ended ranges such as `A2:A` are understood. An open end stops at the last
cell holding a number or formula, except in an `ARRAYFORMULA`.

### Functions particular to Sheets

Daubee analyzes these functions, which are particular to Sheets: `ADD`,
`ARRAYFORMULA`, `ARRAY_CONSTRAIN`, `AVERAGE.WEIGHTED`, `COUNTUNIQUE`,
`COUNTUNIQUEIFS`, `DIVIDE`, `EPOCHTODATE`, `EQ`, `FLATTEN`, `GOOGLETRANSLATE`,
`GT`, `GTE`, `IMCOTH`, `IMLOG`, `IMTANH`, `ISBETWEEN`, `ISDATE`, `ISEMAIL`,
`ISURL`, `JOIN`, `LT`, `LTE`, `MARGINOFERROR`, `MINUS`, `MULTIPLY`, `NE`,
`POW`, `REGEXMATCH`, `SORTN`, `SPLIT`, `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`,
`TO_PURE_NUMBER`, `TO_TEXT`, `UMINUS`, `UNARY_PERCENT` and `UPLUS`.

`QUERY`, `SPARKLINE`, `GOOGLEFINANCE`, `AI` and the `IMPORT...` functions
aren't analyzed: their results come from outside the formula, or can't be
predicted from it.

## Annotating a cell with a unit

An **annotation** is how you tell Daubee what unit a cell represents.
Select a cell, a range, an entire row, or an entire column, then:

1. Type a unit formula into the **Unit formula** box (see below).
2. Click **Annotate**.

Whatever you select is what gets annotated — annotate a whole column and
every cell in that column is treated as carrying that unit (this is the
normal way to annotate a long column of data at once, rather than
annotating cell by cell).

**In Google Sheets**, there are no annotations that follow tables or spill
ranges, and table references aren't read; skip the next three paragraphs.

The selection doesn't have to be contiguous: Ctrl-click (Cmd-click on a
Mac) several cells, ranges, rows, or columns and annotate them all at
once. Each selected area gets its own annotation, and the pane's list,
**Delete all units within selection**, Consolidate, Assert, and **Errors
for selection** all work across every selected area. For Consolidate, an
existing annotation counts as "within" the selection only if a single
selected area covers all of it.

**Table columns.** If you annotate exactly the data rows of an Excel table
column (select the column's data and click **Annotate**), the annotation
*follows the column*: add rows to the table and they carry the unit, remove
rows and the annotation shrinks with the table. The pane shows it as
`Sheet!Table1[Weight]` (the sheet, the table and the column), and the status
line says it follows its table. The table and column are tracked by Excel's
own ids, so renaming either keeps the annotation; if a table is deleted and
made again under the same name, the annotation finds it. If its table or
column is really gone, the pane says so under the annotation, which keeps its
last range until you delete or replace it. Annotating anything other than a
whole column of data (part of a column, a header, several columns) gives an
ordinary fixed-range annotation, and so does annotating part of a following
annotation's range later (it is split into fixed pieces). Untick *Follow
annotated table columns* in [Settings](#settings) to always get fixed ranges
for the annotations you make from then on. Import and export write a
following annotation as `Table1[Weight]` (see [Import and export
units](#import-and-export-units)).

**Spill ranges.** A formula that fills several cells (a dynamic array such as
`=SORT(...)` or `=IMPORTCSV(...)`) spills to a range that grows and shrinks
with the data. If you annotate exactly the cells such a formula spills to
(select the spill and click **Annotate**), the annotation *follows the
spill*: the pane shows it as `Sheet!E1#` (the cell holding the formula) and it
covers whatever the formula spills to now, kept up to date the way a
table-column annotation is. If the formula comes to give a single value, the
annotation shrinks to its cell; if the formula is deleted, the pane says so
under the annotation, which keeps its last range. This is most useful for
spills Daubee can't work out itself (imported data, say), since a range
annotated by hand would go stale when the spill changes size. A spill of one
cell isn't a spill to Excel, so annotating it gives an ordinary annotation.
Untick *Follow annotated spill ranges* in
[Settings](#settings) to always get fixed ranges for the annotations you make
from then on. Check and Infer also read
`E1#` in formulas, as in `=SUM(E1#)`, as the whole spill.

**Formulas that use table references.** Check and Infer read the table
syntax Excel writes in formulas: `[@Weight]` and `Table1[@Weight]` (the
formula's own row), `[@[Net weight]]` (a column name with a space),
`Table1[Weight]` (a whole column), `Table1[[Net weight]:[Price]]` (several
columns), `Table1[[#This Row],[Weight]]`, `Table1[[#Data],[Weight]]` and
`Table1[#Data]`. They mean the cells they stand for, so a calculated column
such as `=[@Weight]*[@Price]` is checked like `=B2*C2`, and `=SUM(Table1[Weight])`
like a sum over the column's range. Not read: `#Headers`, `#Totals` and
`#All` (a header is text, and a totals row isn't a data row), a table on
another sheet, a column or table that doesn't exist, and `[@...]` used
outside the table; the formula is then left alone, as any formula Daubee
can't analyze is, and anything that uses its result is unverifiable.

Once a selection has an annotation, the pane's **Units for selection**
list shows it, along with a **Delete** button to remove it. An annotation
that only partly overlaps the selection (a block of annotated cells that your
selection runs past, or a selection that takes in the heading above it) is
listed too; its **Delete** removes the whole annotation. If your
selection contains several different annotations, they all show up in
the list; a **Delete all units within selection** button appears
above it whenever your selection includes cells of two or more
annotations, so you can clear them out in one step. It deletes each of
those annotations entirely, including one that reaches beyond the
selection, and the confirmation says how many do. Deleting also removes
the number format Daubee added for the unit (see *Remove added formats
when deleting units* in [Settings](#settings)).
Each unit in the list has a copy icon next to it, which copies the unit
formula to the clipboard.

**Copying annotations.** When you copy cells in Excel, the annotations stay
behind (Daubee also clears the border outline that comes along with the paste).
To carry annotations with them, select the cells and click **Copy units**
(it is enabled when the selection holds an annotation), then select a cell
where the copy should start and click **Paste units**. Each annotation lands at
the same position relative to the first cell as it had in the copied selection:
copy `B2:B5` annotated `kg`, paste at `D10`, and `D10:D13` is annotated `kg`.
Only the part of an annotation inside the selection is copied, annotations
that follow a table or a spill are pasted as fixed ranges (as a table column
is followed again if you paste exactly onto one), and annotations the paste
would partly overlap ask first, as when you annotate over them. To move
cells, copy and paste the units, then delete the old annotations. Copy units
doesn't copy the cells' values or formats, and it remembers the units only
until you close the pane.

**In Google Sheets**, borders do come along when you paste, and Daubee can't
remove them; see [What to expect](#what-to-expect).

## Writing a unit formula

A unit formula is built from unit names combined with a few operators:

| Symbol | Meaning | Example |
| --- | --- | --- |
| `-` | multiplication | `kg-m` (kilogram-meters) |
| `/` | division | `m/s` (meters per second) |
| `^` | exponent | `m^2` (square meters) |
| `(` `)` | grouping | `kg-m/(s^2)` |

A unit name is a letter followed by any mix of letters, digits,
underscores, and `$` — either a unit's own canonical name (`kilogram`) or one of
its aliases (`kg`). An exponent is a plain non-negative number (`m^2`),
or a negative number in parentheses (`m^(-1)`, meaning "per meter").
Spaces are fine anywhere you'd naturally put one — `kg - m / s^2` and
`kg-m/s^2` mean exactly the same thing; Daubee strips them out before
reading the formula.

Daubee reads `-` and `/` from left to right, so `a/b-c` means `(a/b)-c`,
not `a/(b-c)`. To divide by several units, put them in parentheses:
`km-second/(mile-second)`, not `km-second/mile-second` (which means
`(km-second/mile)-second`). Daubee writes formulas the same way, adding
the parentheses itself where a denominator needs them.

A few real examples:

- `USD` — US dollars
- `kg-m/s^2` — a force (this is dimensionally the same as `newton`)
- `mi/hr` — miles per hour

If a unit some formula computes matches a *named* unit exactly (like
`newton` for `kg-m/s^2`), Daubee still checks it correctly even if you
never mention `newton` yourself — units are compared by their actual
dimensions, not by spelling.

## Browsing available units

Rather than memorize every unit's exact name, click the **Browse**
button next to the Unit formula box. This opens the **Available units**
dialog, which lists every unit Daubee currently knows about, organized
by category (Currencies, CONVERT units, and any custom dictionaries
you've loaded — see [Unit dictionaries](#unit-dictionaries)). Click any
unit's canonical name or alias to insert it at your cursor position in
the formula box; click one of the syntax tokens (`-`, `/`, `^`, `(`,
`)`) or a digit to insert that instead. This makes building a formula
like `kg-m/s^2` a matter of clicking rather than typing. The **⌫** button removes the last character of the
formula box, and **Clear** empties it.

To find a unit in a long list, type in the **search box** above it. Every
word you type has to be found somewhere in a unit's names, aliases, ISO
code or expansion, or in its category's name, so `btc` and `crypto btc`
both find Bitcoin, and `us dollar` finds `US_dollar`. Only the units that
match are shown, in categories that open for you; clear the box to see
everything again.

A green dot before a unit marks one that takes a metric [magnitude
prefix](#magnitude-prefixes) such as `k` or `M`, and a black dot one that
takes a binary prefix such as `Ki` or `Mi` (`bit` and `byte` have both).
A unit without a dot takes neither. A blue dot at the end of a unit's line
means the unit has a [conversion](#unit-conversions); click it to show the
conversion (`= 5280 foot` beside `mile`), and click it again to hide it. To insert
a prefixed name by clicking,
choose a prefix in the **Metric** or **Binary** menu next to **Prefix**,
above the syntax buttons. The names that can't take it (`joule`, say, when
only `J` does) are greyed out, so click `J` to insert `kJ`. The prefix
applies to one click and then clears.

## Infer Units

**Infer** looks at every formula on the current sheet (following
[references to other sheets](#references-to-other-sheets)) and tries to fill
in units for cells you haven't annotated yet, based on cells around them
that *are* annotated. For example, if `A1` is annotated `USD` and a
formula elsewhere computes `=A1+B1`, Daubee knows `B1` must also be
`USD` for the addition to make sense — if `B1` has no annotation of its
own, Infer offers to add one.

Each offer shows up as a dialog: *"Infer 'USD' as the unit annotation
for cell B1?"* with **Add** and **Skip** buttons. The dialog also offers
**Add all** / **Skip all**, which answer every remaining offer in that
Infer run the same way, so you don't have to click through each one.

Accepting an offer applies the same number formats as annotating by hand
(see [Check Units](#check-units)).

Infer only ever proposes annotations for cells that don't have a formula
of their own (a plain value cell) — it never guesses at what a *formula*
cell's own result should be. That's Check Units' job.

## Automation

The **Unit automation** section of the pane, above **Units for selection**,
holds actions that work out annotations for you. Each is switched on in
[Settings](#settings) (Automation section), and its button doesn't appear
until it is; with none of them switched on, the section isn't shown at all.

### Scan headers

With *Scan column headers for units* and/or *Scan row headers for units*
ticked (both off by default), **Scan headers** looks for headers that name
a unit **inside parentheses or square brackets**, such as `Weight (kg)`,
`Price [USD]` or `Speed ( mi / hr )` (spaces inside the brackets are
ignored). For each one it offers to annotate the plain numbers below a
column header, or to the right of a row header, with that unit. The offer
names the header that prompted it and the range it would annotate, for
example: *Column header "Weight (kg)" (C1) suggests the unit "kg" for
C2:C50 (49 cells). Add this annotation?* — with the usual **Add all** /
**Skip all** buttons.

- **Any header counts, not just the first row or column.** A sheet with
  several sections, each with its own header row, gets an offer for each.
  The numbers under a header run until a text cell, or a gap of more than
  three blank cells in a row. Blank cells before the first number, or
  between numbers, don't end the run, and the blank cells between numbers
  are included in the annotated range.
- **Merged headers** (a header centered over several columns, or a row
  header spanning several rows) cover everything they span. One or two
  sub-header cells (such as "Min" and "Max") between the header and the
  numbers are skipped. A header that is only visually centered, with the
  neighbouring cells left empty rather than merged, covers just its own
  column.
- **Only plain numbers** are annotated: formulas are left to Check Units
  and Infer, and dates are skipped.
- **Nothing is overwritten.** Cells that already have an annotation are
  left alone, and the offer says how many. A cell that a column header and a
  row header assign *different* units is left out altogether, and the status
  message says how many such cells there were.
- Text such as `Item(s)` (a plural marker attached to a word) is not
  taken for a unit.
- **Number formats follow the usual rules.** For a currency header such as
  `(USD)`, Daubee offers a matching currency format for the cells that
  have no currency format yet ("General" or a plain "Number" format),
  exactly as when you annotate by hand (including the choice between the
  default and three-letter-code format, or applying it automatically if
  that Setting is on). For any other unit, the *Autoformat with* Setting
  applies its unit format, but only when every cell is in "General" or a
  plain "Number" format. A cell already formatted for a *different*
  currency than its header is left out and mentioned in the offer, rather
  than being reformatted.

### Wrap dimensionless arguments

Some functions need an argument in one particular unit: `SIN` and the other
trig functions want radians, `DEGREES` wants radians, `RADIANS` wants
degrees, and the securities-pricing functions want the currency chosen in
Settings. Giving one a plain number is flagged by Check Units.
**Wrap dimensionless arguments** (the pane's **Wrap arguments** button)
fixes that by rewriting just the offending argument with
[WITHUNIT](#withunit):

```
=SIN(A1*B1)   →   =SIN(WITHUNIT(A1*B1,"radian"))
```

Tick *Wrap dimensionless arguments with WITHUNIT* in [Settings](#settings)
(Automation section; off by default). The button then becomes available
once Check Units has flagged at least one such argument on the sheet. For
each one it shows the formula before and after and offers **Add** /
**Skip** (or **Add all** / **Skip all**). WITHUNIT (and CONVERTUNIT, for a
`CONVERT`, see below) must be defined in the workbook, and Excel's Undo can't reverse the change, just as for
[Wrap dimensionless results](#wrap-dimensionless-results). Where a function
accepts "any currency", or a value of some unspecified unit, there is no
single unit to suggest, so nothing is offered.

- A **dimensionless first argument of `CONVERT`** is fixed differently:
  `=CONVERT(12,"in","ft")` becomes `=CONVERTUNIT(12,"in","ft")`, which gives
  the value the `from_unit` ("in") as its unit (see
  [CONVERTUNIT](#convertunit)). This applies to a number, a formula or a cell
  without a unit. A cell that already has a different unit is a mismatch,
  and no fix is offered.
- The same button also wraps a **plain number written in a formula next to
  a quantity**: in `=IF(A1>42, …)` with `A1` in miles, the `42` becomes
  `WITHUNIT(42,"mile")`. This applies to a comparison (including the
  conditions of `IFS`), to a number added to or subtracted from a quantity
  (`=A1+5`), to the values of `IF`, `IFS`, `IFNA`/`IFERROR` and `SWITCH`,
  and to the case values of `SWITCH`. The unit comes from the other side.
  Only numbers typed into the formula are wrapped; a cell with no
  annotation is better fixed by annotating it.
- An error that [passed on](#check-units) from another cell is fixed in that
  cell, so nothing is offered for the formulas that only use its result.
- A formula with several problems is fixed one at a time: run Check Units
  again after wrapping to see whether another remains.
- If you edit a formula after Check, the offer for it is skipped (the
  status message says so); run Check again.
- If the number really is in degrees, say, rather than radians, wrap it
  yourself with the right unit, or use `RADIANS`.

**In Google Sheets**, first add the [named
functions](#withunit-and-convertunit). Undo (**Ctrl+Z**) reverses a wrap.

### Wrap dimensionless results

Some formulas give a plain number — `=RAND()`, say — in a cell you have
annotated with a unit such as `kg`. Check Units flags that as a mismatch,
because the value is dimensionless. **Wrap dimensionless results** (the pane's **Wrap results** button) fixes it
by rewriting the formula with [WITHUNIT](#withunit):

```
=RAND()   →   =WITHUNIT(RAND(),"kg")
```

Tick *Wrap dimensionless results with WITHUNIT* in [Settings](#settings)
(Automation section; off by default). The button then becomes available
once Check Units has flagged at least one such cell on the sheet. For each
one it shows the formula before and after and offers **Add** / **Skip**
(or **Add all** / **Skip all**). The unit used is the cell's own annotation.

- WITHUNIT must be defined in the workbook. Ticking the Settings option
  above defines it for you (it ticks *Define the WITHUNIT, CONVERTUNIT
  functions in this workbook* too); if the workbook has a differently
  defined `WITHUNIT`, Daubee leaves it alone, keeps the option off, and says
  so.
- This rewrites the formulas in your cells, and Excel's Undo can't reverse
  it.
- A formula that already starts with WITHUNIT is left alone, as is a
  formula that spills over several cells.
- If the number is dimensionless only because the cells it uses have no
  annotations, annotating *those* cells is usually the better fix.

**In Google Sheets**, add the `WITHUNIT` [named
function](#withunit-and-convertunit) yourself; ticking the setting doesn't
define it. Undo (**Ctrl+Z**) reverses a wrap.

### Import and export units

**Export units** saves every unit annotation in the workbook to a YAML file
(named after the workbook, like `Budget 2026-units.yaml`, in your Downloads
folder), and **Import units** reads one back. That lets you copy annotations to another workbook, edit them in
a text editor, or have a script or an AI assistant draft them for you.

Tick *Enable unit import and export* in [Settings](#settings) (Automation
section; off by default) to make both buttons available.

**In Google Sheets**, the table-column and spill forms of `cells` described below
can't be used.

A units file lists annotations grouped by sheet. Each sheet is named once,
and each of its annotations gives the cells, the unit, and optionally a
reason:

```yaml
sheets:
  "Sales":
    - cells: "B2:B100"
      unit: "US_dollar"
      reason: "header Revenue"
    - cells: "D:D"
      unit: "kg"
    - cells: "Orders[Net weight]"
      unit: "kg"
  "Costs":
    - cells: "5:5"
      unit: "hr"
```

- `cells` is a cell (`B2`), a range (`B2:B100`), a column (`D:D`; `B:D` is
  three columns), a row (`5:5`) or a table column (`Orders[Net weight]`, the
  table's name and the column's name; see [Table
  columns](#annotating-a-cell-with-a-unit)) or a spill (`E1#`, the cell
  holding the formula). An annotation that follows a
  table column or a spill is exported this way, and importing such an entry
  makes an annotation that follows it again, so it keeps growing and
  shrinking with the table or the spill. For `E1#` the cell must hold a
  formula, or the import stops with a message. The table must exist in the workbook and be on
  the entry's sheet (names are matched ignoring capitalization), or the
  import stops with a message. If some cells of the column already have an
  annotation and *Allow overwrite* is off, the rest is annotated as fixed
  ranges instead. A table or column name that has square brackets in it, or
  a table name with spaces, can't be written this way, and its annotation is
  exported as the range it covers.
- `unit` is what you would type in the Unit formula box, so prefixed units
  (`kJ`) and currencies work.
- The sheet name is the heading above its annotations, and it must match a
  sheet in the workbook (capitalization doesn't matter).
- `reason` is optional. It is saved with the annotation. An exported
  annotation that was typed in by hand says `Added by user`.

An annotation added by an import is recorded as `Added by importing <the
file's name>` (an entry's own reason is kept, with the file's name added),
and an export writes that back out.

**Import units** opens a dialog where you choose the file and two options:

- **Allow overwrite of existing unit annotations.** Off by default: cells
  that already have an annotation are left as they are, and only the rest of
  an entry's cells are annotated. On, the imported unit replaces what was
  there (the rest of a larger annotation is kept).
- **Choose dictionaries if needed.** A unit in the file may not be registered
  because the [dictionary](#unit-dictionaries) that defines it is switched
  off. With this ticked, Daubee switches on a built-in group or a custom
  dictionary that defines it. Without it, such a unit stops the import, and
  the message names the dictionary that has it.

An import is **all or nothing.** If anything is wrong — an unknown sheet, a
cell reference Daubee can't read, a unit that can't be parsed, or a unit that
is not registered and that no dictionary defines — nothing is added, no
dictionary is switched on, and the dialog lists every problem it found so you
can fix the file and try again. Otherwise the annotations are saved like any
other, and the status line says how many were added, how many entries were
skipped because all their cells were already annotated, and which
dictionaries were switched on.

After the import, number formats follow the same rules as annotating by
hand: a currency annotation offers the Currency format for the cells in
"General" or a plain "Number" format (one question for each currency, or
applied without asking if that Setting is on), and any other unit gets the
Autoformat unit format when that Setting is on, as long as every cell it
covers is in "General" or a plain "Number" format. The
[audit report](#audit-report) counts annotations added by
import on their own line.

**Annotating with an AI assistant.** The file format is plain enough that an
AI assistant can write it. Give the assistant your workbook (or a description
of it) and the example above, ask it to produce a units file for the cells
that hold quantities, and import the result. Two things make this safe to
try. Import is all or nothing and tells you exactly what it couldn't accept,
so an invented unit name never gets half-applied. And once the cells are
annotated, [Check Units](#check-units) works out the units of the formula
cells and flags any annotation that contradicts a formula, which catches an
assistant's wrong guess. It is enough to annotate the cells you typed
numbers into; Daubee works out the formulas. Turn on *Choose dictionaries if
needed* so a unit that lives in a switched-off dictionary doesn't stop the
import, and leave *Allow overwrite* off unless you want the assistant's
answers to replace annotations you made yourself.

## Check Units

**Check** walks every formula on the current sheet (following
[references to other sheets](#references-to-other-sheets)) and verifies that
every operation is dimensionally consistent: you can't add feet to
kilograms, a `SUM` range has to share one unit throughout, and so on.

For any formula cell whose unit Check Units can work out for certain but
that doesn't yet carry that annotation, it offers to add it: *"Add
'USD' as the unit annotation for cell B4?"* with **Add** / **Skip**.
Accepting these offers is how a spreadsheet gradually ends up with its
formula cells annotated too, not just its raw inputs. Such a cell also
gets the number format that annotating by hand would give it: for a
currency unit, if it is in "General" or a plain "Number" format, its
[Currency format](#currencies) is offered (or applied, if that Setting is
on); any other unit gets the Autoformat unit format when that Setting is
on, if the cell is in "General" or a plain "Number" format. That offer is
made for each annotation you accept, so when you accept many, choose
**Skip all** in it to stop the format offers for the rest of the run (the
annotations are still added).

When a run adds 100 or more annotations (a long column of formula cells, say),
it merges the new ones into ranges when it is done, as [Consolidate](#consolidate)
would: a column of 5,000 cells becomes one annotation with one outline, not
5,000 boxes of one cell each. Excel on the web can't display a sheet with that
much cell-by-cell formatting, and the saved annotations and every redraw stay
small. A smaller run leaves its annotations cell by cell.

Cells that don't check out get a colored border instead of an offer —
see [Reading the borders](#reading-the-borders).

**Errors pass on.** A mismatch or argument error carries to every formula
computed from that result, whatever the operation, and each one names the cell
the error came from. If `C1` is `=A1+B1` with `A1` in `kg` and `B1` in `m`,
then `=C1*2` and `=ROUND(C1, 1)` show the same mismatch *(via cell C1)*. Fix the
cell named, and run **Check** again. A function whose result the error doesn't
affect, such as `COUNT`, shows nothing. A result that is only unverifiable
makes what uses it unverifiable, not wrong.

Run Check Units again any time after editing formulas or annotations;
it only looks at the sheet's current state, so there's no harm in
running it as often as you like.

## References to other sheets

**Check** and **Infer** follow formulas into the other sheets of the same
spreadsheet. For example, `=A1+Data!A1` and `=SUM('Q1 data'!B2:B9)` use the
units of the cells on those sheets. A formula there is worked out too, as is
whatever it refers to, on that sheet or another. In Google Sheets, open-ended
ranges such as `Data!A2:A` are understood.

**Check** reports on the current sheet only. The other sheets get no borders,
errors or offers; run **Check** on each of them to see their own. If a formula
on another sheet has a mismatch or argument error, the error is shown on the
formulas of the current sheet that use its result, naming the cell, such as
`Data!C1`.

**Infer** may offer a unit for a cell on another sheet that a formula on the
current sheet uses: *"Infer 'kilogram' as the unit annotation for cell
Data!A1?"* If you accept, that sheet gets the annotation, its border and any
number format. Offers come only from the formulas of the current sheet; to
get the offers that another sheet's own formulas lead to, run **Infer** there.

Results don't update by themselves when you change a cell or an annotation on
another sheet. Run **Check** or **Infer** again on the sheet that uses it.

Not followed:

- references to other workbooks, and `IMPORTRANGE`
- references through several sheets at once, such as `Sheet1:Sheet3!A1`
- spill references on another sheet, such as `Data!E1#`
- `INDIRECT` text that names another sheet, and `INDIRECT` in a formula on
  another sheet
- table references, such as `Table1[Weight]`, to a table on another sheet or in
  a formula on another sheet

## Synthesizing units for CONVERT

Excel's `CONVERT` function accepts "from" and "to" unit codes with a
metric or binary multiplier prefix attached — `"mm"` (millimeters),
`"kPa"` (kilopascals), `"Kibyte"` (kibibytes), and so on. Daubee
recognizes these by decomposing the prefix and the base unit on the
fly — `mm` is understood as `m` (meter) with a milli prefix — rather
than treating every possible prefixed form as its own separately
listed unit. You can type a prefixed code like `mm` directly into the
Unit formula box and it resolves correctly, the same as typing `m`
itself; the only difference is that a prefixed unit never appears in
the [Available units](#browsing-available-units) dialog, and it's
always treated as its own distinct unit — `mm` is never considered
equal to `m`, the same way `kilogram` and `gram` are already two
separate units in Daubee.

A prefix only applies to a *metric* unit — matching Excel's own
documentation — so `mile`, `foot`, `year`, and other non-metric units
never take one, even though they're perfectly usable unprefixed. (Units
that take a prefix show a green dot in the [Available
units](#browsing-available-units) dialog, and a unit from your own
dictionary can opt in; see [Magnitude prefixes](#magnitude-prefixes).) If you
type a prefix+unit combination Excel doesn't actually recognize, Excel
itself will reject it (the cell shows `#N/A`) the same as it would
without Daubee involved.

For example, `=CONVERT(B3,"mm","cm")` converts the millimeter value in
cell B3 to centimeters. If B3 isn't already annotated, running **Infer**
offers to annotate it `mm`; once B3 is annotated (`mm` or otherwise),
running **Check** offers to annotate the cell containing the `CONVERT`
formula with `cm`.

## Reading the borders

Daubee shows what it finds by drawing a border around a cell. It changes
a cell only in restricted cases: the [wrap buttons](#wrap-dimensionless-arguments)
rewrite formulas with `WITHUNIT`, and accepting an offer to annotate a cell
may apply a number format.
Here's what the border colors tell you:

| Color | Meaning |
| --- | --- |
| 🟦 Blue | A normal unit annotation — this is what the cell represents. |
| 🟥 Red | A genuine mismatch — the formula's operands don't agree on a unit (e.g. adding meters to seconds). |
| 🟧 Amber | An argument to a function needed a specific kind of unit (like a currency, or a dimensionless number) and didn't get one. |
| 🟨 Yellow | Unverifiable — Daubee can't determine a unit here at all (often because it depends on something else that's also unverifiable, or the formula uses a live spreadsheet value Daubee can't simulate). |
| 🟪 Purple | The cell's number format expects a specific currency that isn't a registered unit yet — see [Unit dictionaries](#unit-dictionaries). |

A cell with no border at all simply has nothing to check — it's a plain
number, or a formula whose result is genuinely dimensionless (a count, a
ratio, a boolean, ...).

Annotation borders are dashed and error/warning borders are double-line by
default; **Annotation borders** and **Error/warning borders** in
[Settings](#settings) let you pick *Dashed*, *Line* (a thick solid line),
or *Double-line* for each, and every border in the workbook is redrawn
right away.

If the blue borders are distracting, tick **Hide annotation borders**
(just below the **Annotate** button). The blue borders on
annotated cells disappear; untick it and they come back. Hiding them
doesn't touch the annotations themselves, and the error borders — red,
amber, yellow, and purple — always stay visible, since they point at
something you may need to fix. The setting is saved with the workbook.

## Errors for selection

Below the annotation list, the **Errors for selection** section explains,
in plain language, exactly why a selected cell has a red, amber, yellow,
or purple border — for example: *"Unit mismatch: expected kilogram, got
second."* or *"Unverifiable: depends on cell C4, which is itself
unverifiable."* This is usually the fastest way to understand what
Daubee is flagging without hunting through the formula yourself.

## Consolidate

If a selection contains several individually-annotated cells that all
share the same unit and sit in one contiguous block, **Consolidate**
replaces them with a single annotation covering the whole block. This is
just housekeeping — it doesn't change what Daubee thinks the cells'
units are, only how many separate annotation records exist behind the
scenes. Only annotations that already agree are merged; nothing is
silently changed to make them agree.

## Assert

Sometimes Daubee genuinely can't determine a cell's unit (a yellow
border) even though *you* know what it should be — maybe the formula
uses a function Daubee doesn't simulate, or a live spreadsheet value it
can't read ahead of time. If you've reviewed a yellow-bordered cell and
you're confident it's correct, select it (or a range of them) and click
**Assert**.

Assert doesn't create or change any annotation — it vouches for whatever
is already there: a cell that already has a manual annotation is trusted
as exactly that unit; a cell with no annotation at all is trusted as
plain dimensionless. The next time you run Check Units, an asserted
cell's yellow border clears instead of reappearing, unless something
about the formula actually changes.

## WITHUNIT

A formula that produces a plain number — `RANDBETWEEN(10,100)`, for
example — is dimensionless as far as Daubee can tell, so annotating it
with a unit is flagged as a mismatch. **WITHUNIT** gives such a value a
unit explicitly:

```
=WITHUNIT(RANDBETWEEN(10,100), "units")
```

The second argument is the unit, written as text — a single unit
(`"kg"`) or a unit formula (`"USD/units"`) — or a cell containing that
text. The first argument must be dimensionless; if it already has a unit,
Daubee flags an error rather than silently overriding it. The result then
carries the stated unit everywhere it's used, and Check Units offers to
add a matching annotation.

WITHUNIT isn't built into Excel. It's a named LAMBDA you define once per
workbook, which just returns its first argument, so your numbers don't
change. The easiest way is **Define the WITHUNIT, CONVERTUNIT functions in this
workbook** in [Settings](#settings) (off by default); unticking it removes
the names again. To define it yourself, open Formulas > Name Manager > New,
name it `WITHUNIT`, and set "Refers to" to
`=LAMBDA(value, unit, value)`. It needs a version of Excel with LAMBDA
(Microsoft 365 or Excel 2021 and later).

If you use WITHUNIT with a particular Excel function frequently, it may
be worth defining your own LAMBDA in the Name Manager that wraps it. For
example, define `SINRADIAN` as `=LAMBDA(t, SIN(WITHUNIT(t, "radian")))`.
Then `=SINRADIAN(A1)` does the same as `=SIN(WITHUNIT(A1, "radian"))`,
without writing WITHUNIT each time or putting the angle in an annotated
cell. As with WITHUNIT itself, the argument must be a plain, dimensionless
number. [CONVERTUNIT](#convertunit), below, is another example of this
pattern.

### CONVERTUNIT

**CONVERTUNIT(value, unit1, unit2)** converts a dimensionless number from
`unit1` to `unit2`, with Daubee checking the units:

```
=CONVERTUNIT(A1, "kg", "lbm")
```

It is shorthand for `CONVERT(WITHUNIT(A1, "kg"), "kg", "lbm")`: the result
carries `unit2`, and Daubee flags an error if the two units can't be
converted into one another, or if `value` already has a unit. (For a cell
that is already annotated, use `CONVERT` directly.) Like WITHUNIT it's a
named LAMBDA, and it's defined by the same Settings option. To define it
yourself, add a name `CONVERTUNIT` that refers to
`=LAMBDA(value, unit1, unit2, CONVERT(WITHUNIT(value, unit1), unit1, unit2))`,
after defining `WITHUNIT`.

**In Google Sheets**, add both as named functions instead; see [WITHUNIT and
CONVERTUNIT](#withunit-and-convertunit).

## Unit conversions

A conversion factor is just a number with a unit ratio: `5280` annotated
`ft/mile` means "5280 feet per mile". Put it in a cell, multiply a
distance in miles by that cell, and the result is in feet — with the
factor visible in the sheet and Check Units happy, instead of a magic
number buried in a formula. **Add conversion** writes such a cell for you.

### Add conversion

1. Select a single empty cell.
2. Type a unit formula such as `ft/mile` in the **Unit formula** box.
3. Click **Add conversion** (to the right of **Annotate**).

Daubee puts `5280` in the cell and annotates it `ft/mile`. The value is
always the number for which *value × (the unit formula) = 1*: `ft/mile` is
5280 (5280 feet make a mile), `inch/mile` is 63360, and `meter/km` is 1000
(while `km/meter` is 0.001). With the factor in `F1` and a distance in
miles in `A2`, `=A2*$F$1` is in feet and checks cleanly.

The button is available only when exactly one cell is selected and the unit
formula has a conversion. If you click it and the cell isn't empty, or is
formatted as a currency, text or a date, the status line says
**Conversion not added** and why, and the cell is left alone.

### Which formulas have a conversion

Units convert only into units of the same kind (feet into miles, but not
into seconds). Daubee groups units by the conversions they have, and a
formula has a conversion when every group *cancels*: the exponents of that
group's units add up to zero. So:

| Formula | Result |
| --- | --- |
| `ft/mile` | 5280 |
| `inch/mile` | 63360 (inches to feet to miles) |
| `km/meter` | 0.001 (a prefixed unit counts as the unit times the prefix) |
| `ft-hour/(mile-second)` | 1.4667 (lengths cancel and times cancel) |
| `km^2/mile` | none: length doesn't cancel (total exponent 1) |
| `km/second` | none: length doesn't cancel |
| `ft/ft` | none: nothing to convert |

The order of units in the formula doesn't matter, and the status line names
the kind that doesn't cancel when a formula has no conversion. A unit
without a conversion (a made-up unit like `widget`, or `month`, whose
length varies) can't be converted into anything. Units that aren't a plain
factor apart — temperatures, and currencies, whose rates change — have no
conversions.

### Conversions in the built-in units

Most [CONVERT](#unit-dictionaries) units have a conversion, defined in
terms of one other unit; `foot` is `12 inch`, `mile` is `5280 foot`, `inch`
is `0.0254 meter`, and so on. Chains are followed, so `inch/mile` works.
The values agree with Excel's `CONVERT` function to better than one part
in a billion, except for the atomic mass unit, the electron volt and the
millimeter of mercury, where `CONVERT` has fewer digits than the accepted
value and Daubee uses the accepted value. A `year` is 365.25 days, as in
`CONVERT`. A radian is `57.29577951308232 degree`.

In [Browse](#browsing-available-units), the blue dot at the end of a unit's
line shows the unit's conversion. If the conversion names a unit that
doesn't exist or whose dictionary isn't selected, a note in red says so.

### Conversions in your own dictionaries

A unit in a [dictionary file](#unit-dictionaries) can have one optional
`conversion` field: a constant and a unit, meaning how many of that unit
this one is.

```yaml
old_lengths:
  - canonicalName: furlong
    aliases: [furlongs]
    conversion: "660 foot"
  - canonicalName: league
    aliases: [leagues]
    conversion: "3 mile"
```

The constant is a decimal (`3.1415926`), scientific notation (`5.77e17`),
or a ratio of whole numbers (`17/24`), and may be negative but not zero. A
unit has at most one conversion, so definitions can't contradict each other;
the other unit can come from any dictionary, and conversions chain through
as many units as needed. Daubee refuses to load a dictionary whose
`conversion` isn't a constant and a unit, or whose conversions lead back to
where they started.

If a conversion names a unit from a dictionary that isn't selected, Daubee
asks, in the Unit dictionaries dialog, whether to select the dictionaries
that are needed — one question listing all of them. A conversion naming a
unit no dictionary has simply can't be used.

## Currencies

Daubee understands currency units (`USD`, `EUR`, `Canadian_dollar`, ...)
as a special case, because Excel's own Currency and Accounting number
formats display a currency symbol that Daubee can cross-check against
your annotation:

- **Annotating a cell that has no currency format yet** (Excel's default
  "General" format, or a plain "Number" format such as `#,##0.00`) with a
  currency unit offers to apply a matching Currency number format
  for you (e.g. formatting the cell as `$42.99`). The offer lets you
  choose between the **Default currency format** (`$42.99`) and a
  three-letter currency code format, with the code **before** the number
  (`USD 42.99`) or **after** it (`42.99 USD`). Declining just
  skips the formatting — your annotation is saved either way.
  Deleting the annotation later sets the cell back to "General" again (also
  if it had a "Number" format before) if
  its format is one Daubee would have written for that currency, as long as
  *Remove added formats when deleting units* is ticked in
  [Settings](#settings) (it is by default). A currency format of the same
  shape that you applied yourself is reset too, since Daubee can't tell it
  apart; untick the Setting to keep formats when you delete.
- **Annotating a cell whose format already shows a *different* currency**
  offers to rewrite the format to match your annotation instead of
  blocking the save outright. Declining this one *does* cancel the save,
  since saving without fixing it would leave a real mismatch behind.
- **A cell's number format naming a currency Daubee doesn't have seeded**
  gets a purple border and shows up in Errors for selection, rather than
  a silent block — see [Unit dictionaries](#unit-dictionaries) for how to
  add it.
- **If you later reformat an already-annotated cell to a different
  currency**, selecting that cell shows a small "Cell's format now shows
  ⟨currency⟩ — Update annotation" row with a button, so your annotation
  can be kept in sync without a surprise pop-up.
- **The same applies to an annotated range.** If every cell in the range
  is reformatted to a different currency, the pane offers **Update
  annotation**. If only some cells are, it says how many (for example, "2 of
  6 cells' formats show Euro (EUR), not US_dollar (USD)") and offers
  **Reformat to match**, which sets just those cells back to the annotation's
  currency. The check covers the whole annotated range, not only the cells you
  selected. It applies to annotated cells and ranges of up to 2,000 cells, not
  to whole columns or rows.

**In Google Sheets**, the row appears the next time you select the cells. A
format that shows only a symbol shared by several currencies, such as a plain
`$`, doesn't say which currency it means, so no update is offered for it; a
format with a three-letter code, or one Daubee applied, does.

### Exchange rates

An exchange rate is a ratio of two currencies: `USD/GBP` means "US dollars
per pound". A cell with a currency format can carry such a unit when the
format's currency is the *numerator*, so a cell formatted in dollars can be
annotated `USD/GBP`. A currency format for any other currency is still
refused or offered a rewrite, as above.

### The Currencies data type

Excel's Currencies data type (in Microsoft 365) turns a pair such as
`GBP/USD` into a cell with fields, and `=A1.Price` (or `=A1.[52 week high]`,
or `=FIELDVALUE(A1,"Price")`) reads one of them. Daubee reads the pair's
**Currency** and **From currency** from the cell, and gives these fields the
unit *Currency* per *From currency*, so for `GBP/USD` they are `USD/GBP`:
`Price`, `Change`, `Previous close`, `Open`, `High`, `Low`, `52 week high`
and `52 week low`.

- **Check Units** uses that unit for the formula, so a cell annotated
  `USD/CAD` for `=A1.Price` on a GBP/USD cell is flagged as a mismatch, and
  `=A2*B1`, with `B1` in pounds, comes out in dollars.
- **Annotating** a cell whose formula is just such a field read (`=A1.Price`)
  with a different unit is refused, with a message naming the right unit.
  The annotation is accepted when it matches. For a formula that merely
  contains a field read, such as `=A1.Price*B1`, Check Units reports a wrong
  annotation afterwards instead.
- **Other fields** (`Name`, `Change (%)`, ...) are unverifiable, and so is a
  cell that isn't a currency pair. Reading the cell's fields needs Excel's
  API 1.16, available in Excel on the web, Microsoft 365 and Excel 2024; if it
  isn't there the formula is simply unverifiable.

The dollar currencies also have symbol aliases, so `US$`, `C$`, `A$`,
`NZ$`, `S$`, `HK$`, and `NT$` can be used for US, Canadian, Australian,
New Zealand, Singapore, Hong Kong, and New Taiwan dollars.
When "shortest alias" is in effect (see [Settings](#settings)), these are
the names Daubee prefers for those currencies.

Two related Settings (see below) control whether currency formatting is
applied automatically, and whether it uses a currency's symbol (`$`) or
its three-letter ISO code (`USD`).

**A formula's currency symbol doesn't prove its units are right.** When you
type a formula into a cell in the "General" format, Excel itself gives the
result the number format of the first cell the formula refers to. So
`=A1+A2`, with `A1` in US dollars and `A2` in euros, displays its sum with a
`$` — even though it adds two different currencies. Daubee doesn't do this
and doesn't hide it: run Check Units, which flags the cell.

## Settings

Click **Edit** (in the Daubee tab's Settings group) to open Daubee's
settings:

**In Google Sheets**, choose **Extensions > Daubee > Settings...**. The settings
for following table columns and spill ranges, and for defining `WITHUNIT` and
`CONVERTUNIT`, aren't there.

- **Apply currency format when adding a currency unit** — when checked,
  the "no format yet" currency offer above happens automatically instead
  of asking every time. Ticking *Always do this automatically* in that offer
  turns this on, and also sets the two Settings below to the format you
  chose in it.
- **Use three-letter currency code formats by default** — when checked,
  a currency format shows, for example, `USD 42.99` instead of `$42.99`.
  This is the format used when currency formats are applied
  automatically, and the choice preselected in the offer dialog (where you
  can pick either format each time). The two buttons below it, **Put the code
  before the number** or **after the number** (`USD 42.99` or `42.99 USD`),
  say where the code goes; that applies only to the three-letter-code format,
  not to the symbol formats (`$42.99`), which keep Excel's own layout for
  each currency.
- **Save unit aliases** — when you annotate using an alias (`kg` instead
  of `kilogram`), this controls whether the alias itself or the
  canonical name is what actually gets saved.
- **Save inferred and checked units using the shortest alias** — when
  checked, a unit that Infer Units or Check Units offers to save (and the
  offer's own text) uses the unit's shortest alias (`kg`) instead of its
  canonical name (`kilogram`). If several names are equally short, one
  starting with a capital letter wins. Only names that can be typed into
  an annotation are used, so a symbol such as `Ω` falls back to the next
  shortest name.
- **Define the WITHUNIT, CONVERTUNIT functions in this workbook** —
  adds (or, when unticked, removes) the `WITHUNIT` and `CONVERTUNIT` named
  LAMBDAs described in [WITHUNIT](#withunit). Off by default. If the
  workbook already has a differently-defined name called `WITHUNIT` or
  `CONVERTUNIT`, Daubee leaves it alone.
- **Simplify using unit definitions** — when checked, saving an
  annotation that matches a named unit's own definition (e.g.
  `kilogram-meter/second^2`) automatically rewrites it to that unit's
  name (`newton`) instead of keeping the expanded form.
- **Follow annotated table columns** — when checked (the default),
  annotating exactly the data rows of a table column makes the annotation
  follow the column as rows are added and removed; see
  [Annotating a cell with a unit](#annotating-a-cell-with-a-unit). Unticked,
  such an annotation is a fixed range. The setting is read when you
  annotate: annotations that already follow a column keep following it.
- **Follow annotated spill ranges** — when checked (the default),
  annotating exactly the cells a formula spills to makes the annotation
  follow the spill as it grows and shrinks; see [Annotating a cell with a
  unit](#annotating-a-cell-with-a-unit). Unticked, such an annotation is a
  fixed range. The setting is read when you annotate: annotations that
  already follow a spill keep following it.
- **Remove added formats when deleting units** — when checked (the
  default), deleting an annotation also sets its cells back to the General
  number format, but only where the cell's format is exactly one that
  *Autoformat with* (below) would have written for that annotation's unit,
  such as `0.00 "kg"` — or, for a currency, the Currency format Daubee applies
  (a symbol or code such as `[$$-en-US]` followed by `#,##0.00`). A format
  you chose yourself that has a different shape is left alone, and so is any
  cell another annotation still covers. A currency format of the same shape
  that you applied yourself is reset too, since Daubee can't tell it apart.
  Uncheck the setting to leave formats untouched when you delete
  annotations.
- **Autoformat with** — when checked, saving a unit annotation on
  non-currency cells that are in the "General" format or a plain "Number"
  format also applies, without asking, a matching Custom number format showing the unit alongside the value (e.g. `0.00
  "kg"`). Choose whether the shown unit uses its canonical name or its
  shortest alias (a capitalized one, if several tie), and how many decimal
  digits to show. With the shortest alias, a squared or cubed unit such as
  `square_meter` is written as a power, `m^2`, as it also is in annotations
  that Check and Infer save with the shortest alias.
- **Use a specific currency for securities-pricing functions** — controls
  what currency functions like `PRICE`, `PV`, and `YIELD` (click
  "securities-pricing functions" to see the full list) expect when
  nothing in the formula itself pins down a currency. Uncheck the box to
  let each use *any* currency instead (as long as everything involved
  agrees with itself); check it and pick a currency from the dropdown to
  pin them all to one specific currency, or leave it on "Locale default"
  to follow your computer's own regional settings.
- **Annotation borders** and **Error/warning borders** — the line style
  for the blue annotation borders and for the red, amber, yellow, and
  purple error/warning borders: *Dashed*, *Line*, or *Double-line*.
  Annotation borders default to dashed and error/warning borders to
  double-line.
- **Automation: Scan column headers for units** and **Scan row headers
  for units** — enable the pane's **Scan headers** button, which offers
  annotations taken from headers that name a unit in parentheses or square
  brackets; see [Scan headers](#scan-headers). Both are off by default.
- **Automation: Wrap dimensionless arguments with WITHUNIT** and **Wrap
  dimensionless results with WITHUNIT** — make the pane's **Wrap
  arguments** and **Wrap results** buttons available; see [Wrap dimensionless
  arguments](#wrap-dimensionless-arguments) and [Wrap dimensionless
  results](#wrap-dimensionless-results). Both are off by default. Ticking
  either also ticks *Define the WITHUNIT, CONVERTUNIT functions in this
  workbook* (they need `WITHUNIT`), and unticking that option unticks both.
- **Automation: Enable unit import and export** — make the pane's **Import
  units** and **Export units** buttons available; see [Import and export
  units](#import-and-export-units). Off by default.

## Unit dictionaries

Click **Select dictionaries** (Daubee tab, Units group) to control which
built-in unit groups Daubee makes available (for example, splitting
currencies into "major" and "other" groups, or scientific units into
several groups), and to add your own dictionaries:

**In Google Sheets**, choose **Extensions > Daubee > Unit dictionaries...**.

- **Add from file...** loads a YAML file of custom unit
  definitions from your computer.
- **Add from URL** loads one from a web address instead — useful for
  sharing a shop- or team-wide dictionary without emailing files around.

A dictionary can be in the list only once. Adding a URL that is already
there, or a file with the same contents as one already there (whatever it is
called), is refused with a message saying so. A file with the *name* of one
already added but different contents is taken as a newer version: it
replaces the old one, which keeps its place in the list and whether it is
switched on.

The built-in **Trigonometric** group holds the angle units `degree`
(`deg`, `degrees`), `radian` (`rad`, `radians`) and `gradian` (`gradians`,
`gon`, `gons`; `9/10 degree`). Excel's trig functions
work in radians, so leave it on if you use `SIN`, `COS` and friends with
units (including [Wrap dimensionless
arguments](#wrap-dimensionless-arguments)); switching it off just
declutters the Browse list, and any annotation using those units is then
rejected as unknown.

### Ready-made dictionaries

Ready-made dictionaries are in this repository's `unit-dictionaries` folder.
Add one with **Add from URL**, using its address:

| Dictionary | Address |
| --- | --- |
| SI derived units | `https://psteckler.github.io/daubee/unit-dictionaries/SI-derived-units.yaml` |
| British imperial units | `https://psteckler.github.io/daubee/unit-dictionaries/imperial-units.yaml` |
| US customary units | `https://psteckler.github.io/daubee/unit-dictionaries/US-customary-units.yaml` |
| Electrical units | `https://psteckler.github.io/daubee/unit-dictionaries/electrical-units.yaml` |
| Chemistry units | `https://psteckler.github.io/daubee/unit-dictionaries/chemistry-units.yaml` |
| Time and calendar units | `https://psteckler.github.io/daubee/unit-dictionaries/time-and-calendar-units.yaml` |
| Particle physics units | `https://psteckler.github.io/daubee/unit-dictionaries/particle-physics-units.yaml` |
| Astronomy units | `https://psteckler.github.io/daubee/unit-dictionaries/astronomy-units.yaml` |
| Medicine units | `https://psteckler.github.io/daubee/unit-dictionaries/medicine-units.yaml` |
| Radiation and photometry units | `https://psteckler.github.io/daubee/unit-dictionaries/radiation-and-photometry-units.yaml` |
| Typography units | `https://psteckler.github.io/daubee/unit-dictionaries/typography-units.yaml` |
| Data rates and communications units | `https://psteckler.github.io/daubee/unit-dictionaries/data-rates-and-communications-units.yaml` |
| Energy and fuel units | `https://psteckler.github.io/daubee/unit-dictionaries/energy-and-fuel-units.yaml` |
| Counting and paper units | `https://psteckler.github.io/daubee/unit-dictionaries/counting-and-paper-units.yaml` |
| Cryptocurrency units | `https://psteckler.github.io/daubee/unit-dictionaries/cryptocurrency-units.yaml` |

These dictionaries include any built-in units they depend on, so each works on its own.

A dictionary file is just a set of category names, each listing the
units that belong to it. Here's a small one, defining a new "shipping"
category with three units:

```yaml
shipping:
  - canonicalName: pallet
    aliases: [plt, pallets]
  - canonicalName: container
    aliases: [cntr, containers]
  - canonicalName: containers_per_hour
    aliases: [cph]
    expansion: container/hr
```

Each unit needs a `canonicalName` and an `aliases` list (use `[]` if it
has no aliases). Unit names are matched exactly: Daubee doesn't treat
`pallet` and `pallets`, or `plt` and `PLT`, as the same unit. List every
variant you expect to use — singular and plural, lowercase and uppercase —
as its own alias, as `pallets` is above. The optional `expansion` field
gives a unit its own definition in terms of others already registered —
built-in units work too, like `hr` above (Daubee's own built-in `newton`
is defined the same way, as `kg-m/s^2`). Once loaded, `pallet`/`plt`,
`container`/`cntr`, and `containers_per_hour`/`cph` are all usable in
annotations and show up in the
[Available units](#browsing-available-units) dialog like any built-in
unit.

**Names must be unique, but a unit may be repeated.** A unit name or alias
can belong to only one unit. If any name in your file is already used for a
*different* unit — by a built-in unit, by a dictionary you added earlier, or
by another unit in the same file — Daubee doesn't load the dictionary at all
and says which names clash (for example: *"m" (an alias of "furlong") is
already used for "meter"*). Fix the file and add it again. It never loads
part of a dictionary. A dictionary already added that later turns out to
clash (say, after a built-in group is switched on) is left out the same way,
and the pane shows the message when you open Browse.

A dictionary may, though, repeat a unit that is already known, as long as it
is the same unit: the same canonical name, no alias that belongs to another
unit, and the same `conversion` (or none, in both). The repeat adds its new
aliases and prefix names to the unit, and an `expansion` the unit lacked;
the unit still appears once in Browse. An `expansion` or ISO code that
disagrees with the existing one, or a conversion that differs or is on only
one side, is refused with a message saying what differs. This lets a
dictionary carry the units it depends on, and lets two dictionaries overlap.

If a category in your file has the same name as one that already exists —
ignoring capitalization, spaces, hyphens, and underscores, so `Distance`,
`distance`, and `Weight and mass` / `weight_and_mass` each match — its units
are added to that category rather than starting a second one.

An `expansion` also makes the unit interchangeable with its definition
when Infer Units and Check Units compare units: `containers_per_hour`
and `container/hr` count as the same unit, and so do the built-in `watt`
and `joule/second`, or `kWh` (defined as `kW-hour`) and `kW-hour`. This is
about dimensions only — Daubee doesn't track scale factors, so a bare
number like the `100` in a cents-to-dollars conversion is invisible to it.
To state a conversion factor, put it in a cell and annotate that cell with
the unit ratio (a `100` annotated `cents/US_dollar`) — or let [Add
conversion](#unit-conversions) do it for you — or use
[WITHUNIT](#withunit) to give a number its unit inside a formula.

This is also where you'd add a currency Daubee doesn't already know
about, if you ever hit a purple "currency not found" border.

### Magnitude prefixes

Some units take a magnitude prefix: `k` + `m` is `km`, `M` + `B` is `MB`.
Daubee uses Excel's own prefix letters, the ones `CONVERT` accepts:

- **Metric:** `Y` yotta, `Z` zetta, `E` exa, `P` peta, `T` tera, `G` giga,
  `M` mega, `k` kilo, `h` hecto, `e` deka, `d` deci, `c` centi, `m` milli,
  `u` micro, `n` nano, `p` pico, `f` femto, `a` atto, `z` zepto, `y` yocto.
- **Binary:** `Ki` kibi, `Mi` mebi, `Gi` gibi, `Ti` tebi, `Pi` pebi,
  `Ei` exbi, `Zi` zebi, `Yi` yobi.

These are Excel's spellings, not always the standard SI ones: deka is `e`
(not `da`) and micro is `u` (not `µ`). They are case-sensitive: `M` is mega
and `m` is milli.

The built-in metric units take the metric prefixes, and `bit` and `byte`
also take the binary ones. In your own dictionary, add `prefixable` to a unit
and list which of its names take which kind of prefix:

```yaml
data:
  - canonicalName: baud
    aliases: [Bd, bauds]
    prefixable: { metric: [Bd] }
  - canonicalName: word
    aliases: [wd, words]
    prefixable: { binary: [wd] }
```

With this, `kBd`, `MBd`, `Kiwd` and the like are recognized. Only the names
you list take a prefix (so `kbauds` is not a unit), each must be one of the
unit's own names, and a metric-only name doesn't take a binary prefix. A
name that already exists always wins over a prefixed reading: `cal` stays
calorie and is never "centi-`al`". As with the built-in prefixed units, a
prefixed unit is its own unit and is never considered equal to the base
unit — `km` and `m` don't match, and Daubee doesn't track the factor of
1000 between them.


## Audit report

Click **Generate report** (Daubee tab, Audit group) to produce a PDF
summarizing how much Daubee has actually been used in this workbook:
how many unit annotations exist (broken down by whether they were typed
by hand, inferred, added via Check Units, or imported from a file), how many errors have been
detected, and how many cells have needed an Assert. These are
**cumulative, lifetime counts** — a running tally of everything Daubee
has ever found or created in this workbook, not a snapshot of what
exists right now, so the report reflects how much value the tool has
actually delivered over time even after annotations get cleaned up or
consolidated.

Choose whether to report on just the current sheet or the whole
workbook; a whole-workbook report includes both the combined totals and
a sheet-by-sheet breakdown table.

**In Google Sheets**, choose **Extensions > Daubee > Audit report...**, then
**Current sheet** or **Whole spreadsheet**, and the PDF downloads.

## Tips

- **A cell with no border isn't a problem** — it just means there's
  nothing for Daubee to check there (a plain value, or a genuinely
  dimensionless result).
- **Circular references can be analyzed.** If a set of formulas refer to
  one another, but something in the loop pins down a real unit,
  Check Units can work it out — it only falls back to "unverifiable" when
  nothing in the loop actually determines an answer.
- **Powers: `^` and `POWER`** — `=A1^2` and `=POWER(A1, 2)` mean the
  same thing, and raise the cell's unit to that power (`kg` becomes
  `kg^2`; `SUM(A1:A7)^2` works too). The exponent can be a number, a
  cell, or arithmetic on those (`A1^(B1/2)`), but not a function call;
  Daubee reads the cell's current value, so the result can change if that
  value does. The result has to have whole-number unit exponents:
  `(m^2)^0.5` is `m`, but `m^0.5` is flagged, since a unit formula can't
  express it. The exponent itself must be dimensionless, and a
  dimensionless value stays dimensionless whatever the power.
- **Named LAMBDA formulas from the Name Manager are understood too** —
  calling a named LAMBDA directly (`AddTax(A1)`), or passing one by
  reference into `REDUCE`, `SCAN`, `MAKEARRAY`, `MAP`, `BYCOL`, or
  `BYROW`, works the same as writing the LAMBDA inline.
- **Copying a sheet copies its annotations — with two conditions.** (This
  describes Excel; for Sheets, see [Where your annotations are
  kept](#where-your-annotations-are-kept).)
  Excel doesn't tell Daubee which sheet a new one was copied from, so
  Daubee infers it from Excel's default copy name: a new sheet called
  `Sales (2)` is treated as a copy of `Sales`, and gets its own copy of
  that sheet's annotations, errors, and assertions. This only works if the
  Daubee pane is open when you make the copy, and if the copy still has
  its default name when it's created (renaming it afterward is fine). A
  copy made with the pane closed, or given a different name in the Move or
  Copy dialog, keeps the borders but not the annotations — re-annotate it,
  or copy the sheet again with the pane open.
- **When in doubt, run Check Units.** It's the fastest way to see whether
  your latest edit introduced a problem.

## Function guide

Most functions do what you'd expect: `ABS`, `INT` and `ROUND` keep the unit
of their argument, `SUM` keeps the unit of what it adds. This section covers
the ones where Check Units may behave differently from what you might guess.
The list below is not a comprehensive list of every function Daubee understands.

"Flagged" below means the formula gets a border and an error from Check Units
(see [Reading the borders](#reading-the-borders)).

### Where the units must agree

- **`+`, `-` and the comparisons (`<`, `>`, `=`, ...)** — both sides need the
  same unit, and *a bare number is not a number in every unit*: it has no
  unit at all. `=A1+5` with `A1` in `kg` is flagged, and so is
  `=IF(A1<5, ...)`. Daubee offers to wrap the number, giving
  `=A1+WITHUNIT(5, "kilogram")` (see [Wrap dimensionless
  arguments](#wrap-dimensionless-arguments)). Multiplying or dividing by a
  bare number is fine: `=A1*2` is still in `kg`.
- **`IF`, `IFS`, `IFERROR`, `IFNA`, `SWITCH`** — any of the results could be
  returned, so they must all have one unit, and that is the unit of the
  formula. `=IF(A1>0, B1, C1)` with `B1` in `USD` and `C1` in `EUR` is
  flagged; so is `=IF(A1>0, B1, 0)` with `B1` in `USD`, because `0` has no
  unit. `SWITCH` also needs its case values to have the unit of the
  expression it tests.
- **`SUM`, `AVERAGE`, `MIN`, `MAX`, `MEDIAN`, `GCD`, `LCM`, ...** — every
  argument in one unit, and the result has it. `=SUM(A1:A3)` with `A1:A2` in
  `kg` and `A3` in `m` is flagged.
- **`SUMIF`, `SUMIFS`, `AVERAGEIF`, `MAXIFS`, ...** — only the range being
  summed (or averaged) counts; the criteria ranges and criteria are filters
  and can be in any unit. `=SUMIF(A1:A9, ">5", B1:B9)` has the unit of
  `B1:B9`, whatever `A1:A9` is.
- **`MOD`, `CEILING`, `FLOOR`, `MROUND`** — the number and the divisor or
  significance must share a unit, and the result has it. `=CEILING(A1, B1)`
  with `A1` in `m` and `B1` in `s` is flagged. (`ROUND`, `ROUNDUP`,
  `ROUNDDOWN` and `TRUNC` are different: they keep the unit of the number,
  and the digit count must be a plain number.)

### Where the unit changes in the result, or is discarded

- **`*`, `/`, `PRODUCT`, `SUMPRODUCT`** — the units multiply: `=A1*B1` with
  `kg` and `m` is in `kg-m`, and `m` times `m^(-1)` is a plain number.
  `=SUMPRODUCT(A1:A9, B1:B9)` with `kg` and `USD/kg` is in `USD`.
- **`SQRT`** — halves the exponents, so the unit must be a perfect square:
  `m^2` becomes `m`, but the square root of `m` is flagged, since no unit
  formula can say "half a meter". (For `^` and `POWER`, see
  [Tips](#tips).)
- **`VAR`, `SUMSQ`, `DEVSQ`** — square the unit: `=VAR(A1:A9)` over `m` is in
  `m^2`. The functions that measure spread in the original scale keep it:
  `STDEV`, `AVEDEV`, `GEOMEAN`, `MEDIAN`, `MODE`, `PERCENTILE`, `LARGE`.
  `SLOPE` is the unit of the y values per the unit of the x values, such as
  `kg/m`.
- **`COUNT`, `RANK`, `CORREL`, `SIGN`** — the result is a plain number
  whatever the units of what they read.

### Where an argument needs a particular unit, or none

- **`SIN`, `COS`, `TAN`, ...** — the argument must be in `radian`, and the
  result is a plain number. A cell in `degree` is flagged, and so is a plain
  number. Convert with `RADIANS(A1)` (which takes degrees and returns
  radians) or wrap it: `=SIN(WITHUNIT(A1, "radian"))`. `DEGREES` goes the
  other way.
- **`LN`, `EXP`, `FACT`** — the argument must be a plain number, and so is the
  result. A ratio of like units counts as plain: `=EXP(A1/A2)` with both in
  `m` is fine.
- **`CONVERT`** — the first argument must already be in the `from_unit`, and
  the result is in the `to_unit`. `=CONVERT(A1, "kg", "lbm")` with `A1` in
  `kg` gives `lbm`; with `A1` in `m` it's flagged, and so is converting
  between families (`kg` to `J`). A plain number as the first argument is
  fixed with `CONVERTUNIT`, see [WITHUNIT](#withunit). Units that Excel's
  `CONVERT` doesn't know are covered in [Synthesizing units for
  CONVERT](#synthesizing-units-for-convert).
- **Text functions (`MID`, `LEN`, `UPPER`, `SEARCH`, `SUBSTITUTE`, ...)** — a
  quantity can't be used as text: `=LEN(A1)` with `A1` in `kg` is flagged, and
  so is a unit in a position or count argument, as in `=MID(A2, A1, 3)`. A
  plain number is fine. Functions that build a label accept quantities:
  `TEXT`, `FIXED`, `CONCATENATE`, `CONCAT` and `TEXTJOIN`, as in
  `=CONCATENATE(A1, " kg")`. A text result isn't a quantity, so it can't be
  annotated with a unit.
- **Conditions and options** — a number standing for `TRUE` or `FALSE`, or one
  choosing how a function behaves, can't be a quantity. This covers the
  arguments of `AND`, `OR`, `XOR` and `NOT`, the conditions of `IF` and `IFS`,
  and options such as `cumulative` in `NORM.DIST`, the last argument of
  `VLOOKUP`, sort orders and match modes. Tests such as `ISNUMBER` and
  `ISBLANK` accept any unit.

### Dates and money

- **Date functions** — a date itself has no unit (it is a position in time).
  Functions that return a span of time have units: `DAYS`, `DAYS360`, `NETWORKDAYS`
  and `DATEDIF(..., "d")` give `day`; `DATEDIF(..., "m")` gives `month`;
  `DATEDIF(..., "y")` and `YEARFRAC` give `year`. `YEAR`, `WEEKDAY` and
  `HOUR` are plain numbers, and `EDATE`'s month count must be one. Adding a
  bare number to a duration is flagged like any other: `=A3+5` with `A3` in
  `day` needs `WITHUNIT(5, "day")`.
- **Date arithmetic** — Daubee recognizes dates from functions such as `TODAY`,
  `NOW`, `DATE` and `EDATE`, and from typed numbers with a date format. A date
  plus or minus a plain number or a quantity in `day` is a date. Adding another
  unit of time, such as `hour` or `year`, is an error, because the spreadsheet
  counts in days; convert it first, as in
  `=TODAY()+CONVERT(A1, "hr", "day")`. One date minus another is a plain number
  of days, which you may annotate `day`. These rules apply to `+` and `-`;
  `=SUM(B1, A1)` with a date in `B1` and days in `A1` is still flagged. A date
  cell that has its own unit annotation is treated as that quantity.
- **Financial functions (`PV`, `FV`, `PMT`, `IPMT`, `XNPV`, ...)** — the
  payments and balances must be in one currency, which is the result's, and
  the rate and number of periods must be plain numbers. `=FV(0.05, 10, A1, A2)`
  with `A1` in `USD` and `A2` in `EUR` is flagged, and so is a payment in
  `kg`. `NPER`, `RATE`, `IRR` and `XIRR` return plain numbers; `DURATION` is
  in `year`.
- **Depreciation (`SLN`, `SYD`, `DB`, `DDB`)** — cost and salvage in one
  currency, which is the result's: `=SLN(A1, A2, 10)` with `USD` and `EUR` is
  flagged.
- **Securities pricing (`DOLLARDE`, `TBILLPRICE`, ...)** — these have no
  currency in their arguments, so their results take the one chosen by the
  "Use a specific currency for securities-pricing functions" setting (see
  [Settings](#settings)).

### Lookups, arrays, and LAMBDAs

- **`INDEX`, `VLOOKUP`, `CHOOSE`** — the result has the unit of the cell it
  returns, not of the whole range: `=INDEX(A1:A2, 2)` with `A1` in `m` and
  `A2` in `kg` is in `kg`, and `VLOOKUP` takes the unit of the column it
  reads. The lookup value must match the unit of the column searched:
  `=VLOOKUP(D1, A1:B9, 2, 0)` is flagged if `D1` is in `s` and `A1:A9` in
  `m`. `MATCH` returns a position, a plain number, but its lookup value must
  also match. `CHOOSE` with a literal index takes the unit of the argument it
  picks.
- **Functions that spill (`TRANSPOSE`, `HSTACK`, `VSTACK`, `TAKE`, `MMULT`,
  ...)** — each cell of the result gets the unit of the cell it came from.
  `MMULT` multiplies the unit of a row by the unit of a column.
  `SEQUENCE`, `RANDARRAY` and `MUNIT` give plain numbers.
- **`GROUPBY` and `PIVOTBY`** — the values in the result have the unit of the
  values you aggregate, including any totals. Which headers appear in the spill
  follows Excel: with `field_headers` omitted, they are detected when the
  first value is text and the second a number.
- **`LET`, named `LAMBDA`s, and `REDUCE`, `SCAN`, `MAP`, `BYROW`, ...** — a
  `LET` name has the unit of its value, and an applied `LAMBDA` is analyzed
  with the units of the data you pass it. `REDUCE` with a product compounds
  the unit once per element: multiplying three values in `m` is `m^3`.

### Data from elsewhere, and what Daubee can't see

- **`IMPORTCSV`, `IMPORTTEXT`** — the data can't be known in advance, so the
  result is unverifiable: it is left alone, and so is anything that uses it.
  Their `skip_rows` and `take_rows` arguments must be plain numbers.
- **`PY`** — Python in Excel runs arbitrary code, which Daubee doesn't read, so
  the result is unverifiable: it is left alone, and so is anything that uses
  it, whatever the code does with cells it reads. The output-type argument
  must be a plain number. If you know the result's unit, annotate the cell
  and vouch for it with [Assert](#assert).
- **`GETPIVOTDATA`** — a value read from a PivotTable has the unit of the
  source column its data field summarizes, changed by how it is aggregated:
  Sum, Average, Min, Max and the standard deviations keep the unit, Count is
  a plain number, variances square the unit, and Product can't be known. A
  "Show Values As" percentage or rank is a plain number.
- **`FIELDVALUE` and `INDIRECT`** — the result takes the unit of the cell the
  function ends up reading. `FIELDVALUE` matches a field to a column header
  by its exact text: a column titled `Language` isn't found by the field
  `Official language`.
- **Formulas Daubee doesn't understand** — a function it doesn't know, or
  text joined with `&`, isn't analyzed. Another formula that uses its result
  is unverifiable.
- **`WITHUNIT` and `CONVERTUNIT`** — in Excel, these are `LAMBDA`s defined by
  Daubee in the Name Manager (in Sheets, [named
  functions](#withunit-and-convertunit)). `WITHUNIT` gives a plain number a unit, and
  refuses a value that already has one; `CONVERTUNIT` converts a plain
  number from one unit to another. See [WITHUNIT](#withunit).
