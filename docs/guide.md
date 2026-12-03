# Usage Guide

[한국어](guide.ko.md)

This guide covers workbook construction, styling, themes, annotation-based exports, and sheet features in `kotlin-excel-dsl`.

## Table of Contents

- [Packages and Imports](#packages-and-imports)
- [Building Workbooks with the DSL](#building-workbooks-with-the-dsl)
  - [Sheets, Columns, and Data Sources](#sheets-columns-and-data-sources)
  - [Supported Cell Value Types](#supported-cell-value-types)
  - [Number Formatting](#number-formatting)
  - [Multi-Sheet Workbooks](#multi-sheet-workbooks)
  - [Writing Output and Custom Renderers](#writing-output-and-custom-renderers)
- [Styling in the DSL](#styling-in-the-dsl)
  - [Available Style Properties](#available-style-properties)
  - [Global Styles](#global-styles)
  - [Column-Level Styles](#column-level-styles)
  - [Inline Column Styles](#inline-column-styles)
  - [Separate Header and Body Styles](#separate-header-and-body-styles)
  - [Conditional Styling](#conditional-styling)
  - [Style Resolution and Priority](#style-resolution-and-priority)
- [Themes](#themes)
  - [Built-In Themes](#built-in-themes)
  - [Custom Themes](#custom-themes)
- [Annotation-Based Export and Styling](#annotation-based-export-and-styling)
  - [Basic Annotation Export](#basic-annotation-export)
  - [HeaderStyle and BodyStyle](#headerstyle-and-bodystyle)
  - [ConditionalStyle](#conditionalstyle)
  - [Annotation Style Enums](#annotation-style-enums)
  - [HEX Color Support](#hex-color-support)
  - [Annotation Style Priority](#annotation-style-priority)
- [Sheet Features](#sheet-features)
  - [Header Groups](#header-groups)
  - [Column Width](#column-width)
  - [Freeze Panes](#freeze-panes)
  - [Auto Filter](#auto-filter)
  - [Alternate Row Styling](#alternate-row-styling)
  - [Formulas](#formulas)

## Packages and Imports

When you depend on `io.clroot.excel:excel-dsl`, commonly used symbols are re-exported in the top-level `io.clroot.excel` package:

- `excel`, `excelOf`, `writeTo`
- `Excel`, `Column`
- `ExcelDocument`, `Sheet`, `ColumnDefinition`, `ColumnWidth`, `HeaderGroup`, `chars`, `auto`
- `CellStyle`, `Color`, `Alignment`, `BorderStyle`, `ColumnStyleConfig`, `Theme`
- Core exceptions (`ExcelException`, `ExcelConfigurationException`, `ExcelDataException`, `ExcelWriteException`, `ColumnNotFoundException`, `StyleException`)

Additional APIs live in their module packages:

- `io.clroot.excel.render.*` — `toByteArray`, `PoiRenderer`, `ExcelRenderer`, and the `writeTo(output, renderer)` overload
- `io.clroot.excel.core.model.formula` — `formula(...)` helper
- `io.clroot.excel.core.dsl.*` — `fontColor(...)`, `backgroundColor(...)`, `ExcelTheme`
- `io.clroot.excel.annotation.*` and `io.clroot.excel.annotation.style.*` — `@HeaderStyle`, `@BodyStyle`, `@ConditionalStyle`, `ConditionalStyler`, `StyleColor`, `StyleAlignment`, `StyleBorder`
- `io.clroot.excel.parser.*` — `parseExcel`, `ParseResult`, `ParseConfig`, `HeaderMatching`, `OnError`, `ParseError`, `ExcelParseException`

## Building Workbooks with the DSL

### Sheets, Columns, and Data Sources

Use `excel { ... }` to define sheets, columns, and row sources:

```kotlin
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.render.writeTo
import java.io.FileOutputStream

data class User(val name: String, val age: Int)

val document = excel {
    sheet<User>("Users") {
        column("Name") { it.name }
        column("Age") { it.age }
        rows(users)
    }
}

FileOutputStream("users.xlsx").use { output ->
    document.writeTo(output)
}
```

`rows` accepts any `Iterable<T>`. For large datasets, adapt a `Sequence<T>` with `asIterable()` so rows stream without materializing an intermediate list.

### Supported Cell Value Types

`PoiRenderer` writes each cell according to the runtime value returned by a column extractor:

| Value type | Rendered Excel representation |
|---|---|
| `null` | Blank cell |
| `String` | String cell |
| `Number` | Numeric cell (`toDouble()`) |
| `Boolean` | Boolean cell |
| `LocalDate` | Date cell with `"yyyy-mm-dd"` number format |
| `LocalDateTime` | Date-time cell with `"yyyy-mm-dd hh:mm:ss"` number format |
| `Formula` | Excel formula cell (via `formula(...)`) |
| Any other type | String cell using `value.toString()` |

### Number Formatting

Set Excel number formats through `numberFormat(...)` inside a style block:

```kotlin
sheet<Product>("Products") {
    column("Price", bodyStyle = { numberFormat("#,##0") }) { it.price }
    column("Discount Rate", bodyStyle = { numberFormat("0.0%") }) { it.rate }
    rows(products)
}
```

### Multi-Sheet Workbooks

Add multiple `sheet<T>("...")` blocks inside `excel { ... }`:

```kotlin
excel {
    sheet<Product>("Products") {
        column("Name") { it.name }
        column("Price") { it.price }
        rows(products)
    }
    sheet<Order>("Orders") {
        column("Order ID") { it.id }
        column("Amount") { it.amount }
        rows(orders)
    }
}.writeTo(output)
```

### Writing Output and Custom Renderers

`ExcelDocument` provides two rendering extensions:

- `document.writeTo(output)` — streams directly to an `OutputStream` using `PoiRenderer()`
- `document.toByteArray()` — renders into an in-memory `ByteArray`

To adjust the Apache POI SXSSF row window (default `100` rows in memory) or plug in a custom `ExcelRenderer`, pass a renderer instance explicitly:

```kotlin
import io.clroot.excel.render.PoiRenderer
import io.clroot.excel.render.writeTo

document.writeTo(output, PoiRenderer(rowAccessWindowSize = 200))
```

## Styling in the DSL

### Available Style Properties

Inside any `CellStyleBuilder` block (`header`, `body`, `style`, `headerStyle`, `bodyStyle`, `alternateRowStyle`), you can configure:

| Method | Type | Description |
|---|---|---|
| `backgroundColor(color)` | `Color` | Cell fill color (`Color(r, g, b)` or constants `WHITE`, `BLACK`, `GRAY`, `LIGHT_GRAY`, `RED`, `GREEN`, `BLUE`) |
| `fontColor(color)` | `Color` | Font color |
| `bold()` | — | Bold font |
| `italic()` | — | Italic font |
| `align(alignment)` | `Alignment` | `LEFT`, `CENTER`, or `RIGHT` |
| `border(style)` | `BorderStyle` | `NONE`, `THIN`, `MEDIUM`, or `THICK` (applied to all four sides) |
| `numberFormat(format)` | `String` | Excel format pattern such as `"#,##0"`, `"#,##0.00"`, or `"0%"` |

### Global Styles

Apply default styles to headers and body cells across all sheets in the workbook:

```kotlin
import io.clroot.excel.Alignment
import io.clroot.excel.BorderStyle
import io.clroot.excel.Color
import io.clroot.excel.core.dsl.excel

excel {
    styles {
        header {
            backgroundColor(Color.GRAY)
            fontColor(Color.WHITE)
            bold()
            align(Alignment.CENTER)
        }
        body {
            border(BorderStyle.THIN)
        }
    }
    sheet<User>("Users") {
        column("Name") { it.name }
        column("Age") { it.age }
        rows(users)
    }
}.writeTo(output)
```

### Column-Level Styles

Target columns across sheets by header name inside `styles { ... }`:

```kotlin
excel {
    styles {
        header {
            backgroundColor(Color.GRAY)
            bold()
        }
        column("Price") {
            header {
                backgroundColor(Color.BLUE)
            }
            body {
                align(Alignment.RIGHT)
                numberFormat("#,##0")
            }
        }
    }
    sheet<Product>("Products") {
        column("Name") { it.name }
        column("Price") { it.price }
        rows(products)
    }
}.writeTo(output)
```

### Inline Column Styles

Apply a body style directly on a single column definition:

```kotlin
excel {
    sheet<Product>("Products") {
        column("Name") { it.name }
        column("Price", style = { align(Alignment.RIGHT); bold() }) { it.price }
        rows(products)
    }
}.writeTo(output)
```

### Separate Header and Body Styles

Define distinct `headerStyle` and `bodyStyle` blocks on a column:

```kotlin
excel {
    sheet<Product>("Products") {
        column("Name") { it.name }
        column(
            "Price",
            headerStyle = { backgroundColor(Color.BLUE); fontColor(Color.WHITE); bold() },
            bodyStyle = { align(Alignment.RIGHT); numberFormat("#,##0") },
        ) { it.price }
        rows(products)
    }
}.writeTo(output)
```

### Conditional Styling

Evaluate a `CellStyle` dynamically for each cell value during rendering:

```kotlin
import io.clroot.excel.Color
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.core.dsl.fontColor

excel {
    sheet<Transaction>("Transactions") {
        column("Description") { it.description }
        column(
            "Amount",
            conditionalStyle = { value: Int? ->
                when {
                    value == null -> null
                    value < 0 -> fontColor(Color.RED)
                    value > 1_000_000 -> fontColor(Color.GREEN)
                    else -> null
                }
            },
        ) { it.amount }
        rows(transactions)
    }
}.writeTo(output)
```

You can combine `bodyStyle` and `conditionalStyle` on the same column; the conditional style merges on top of the resolved body style:

```kotlin
column(
    "Amount",
    bodyStyle = { bold(); align(Alignment.RIGHT) },
    conditionalStyle = { value: Int? ->
        if (value != null && value < 0) fontColor(Color.RED) else null
    },
) { it.amount }
// Negative values render as: bold + right-aligned + red font
// Non-negative values render as: bold + right-aligned
```

Convenience helpers in `io.clroot.excel.core.dsl`:
- `fontColor(Color)` — returns a `CellStyle` with only `fontColor` set
- `backgroundColor(Color)` — returns a `CellStyle` with only `backgroundColor` set

### Style Resolution and Priority

The renderer resolves styles in two phases:

1. **Base style selection** (the first non-null level wins; earlier levels do not merge with lower ones):
   - **Headers**: inline `headerStyle` → `styles { column(name) { header { ... } } }` → global `styles { header { ... } }` (or `theme.headerStyle` if no global header style is set). Group headers always use the global or theme header style.
   - **Body cells**: inline `style` / `bodyStyle` → `styles { column(name) { body { ... } } }` → global `styles { body { ... } }` (or `theme.bodyStyle` if no global body style is set).
2. **Layered merges** (applied on top of the resolved body style using `CellStyle.merge`, where non-null properties override and `bold` / `italic` combine via logical OR):
   - `alternateRowStyle` — merged on even-indexed data rows (`0, 2, 4, ...`).
   - `conditionalStyle` — merged last (highest priority).
   - **Automatic date format** — for `LocalDate` (`"yyyy-mm-dd"`) and `LocalDateTime` (`"yyyy-mm-dd hh:mm:ss"`), applied to `numberFormat` on that cell.

## Themes

### Built-In Themes

Pass a `Theme` to `excel(theme = ...)` or `excelOf(data, theme = ...)`:

```kotlin
import io.clroot.excel.Theme
import io.clroot.excel.core.dsl.excel

excel(theme = Theme.Modern) {
    sheet<User>("Users") {
        column("Name") { it.name }
        column("Age") { it.age }
        rows(users)
    }
}.writeTo(output)
```

| Theme | Header Style | Body Style |
|---|---|---|
| `Theme.Modern` | `Color(59, 89, 152)` blue background, white bold centered text, thin border | Thin border |
| `Theme.Minimal` | Bold left-aligned text, thin border, no background | No border |
| `Theme.Classic` | Light-gray background, black bold centered text, medium border | Thin border |

### Custom Themes

Implement `io.clroot.excel.theme.Theme` (or `io.clroot.excel.core.dsl.ExcelTheme`) to share corporate or report styles across workbooks:

```kotlin
import io.clroot.excel.Alignment
import io.clroot.excel.BorderStyle
import io.clroot.excel.CellStyle
import io.clroot.excel.Color
import io.clroot.excel.Theme

object BrandTheme : Theme {
    override val headerStyle = CellStyle(
        backgroundColor = Color(30, 64, 175),
        fontColor = Color.WHITE,
        bold = true,
        alignment = Alignment.CENTER,
        border = BorderStyle.THIN,
    )

    override val bodyStyle = CellStyle(
        border = BorderStyle.THIN,
    )
}
```

## Annotation-Based Export and Styling

### Basic Annotation Export

Annotate a class with `@Excel` and properties with `@Column`:

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.excelOf

@Excel
data class User(
    @Column("Name", width = 20, order = 1) val name: String,
    @Column("Age", order = 2) val age: Int,
)

excelOf(users, sheetName = "Users", theme = Theme.Modern).writeTo(output)
```

`@Column` parameters:
- `header` — header text (required)
- `width` — fixed character width (`0` uses automatic width)
- `format` — optional metadata pattern stored on the column definition
- `order` — sort order (smaller values appear first; defaults to `Int.MAX_VALUE`)
- `aliases` — alternative header names matched during parsing

### HeaderStyle and BodyStyle

Apply `@HeaderStyle` and `@BodyStyle` at class level (all columns) or property level (specific column):

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.annotation.BodyStyle
import io.clroot.excel.annotation.HeaderStyle
import io.clroot.excel.annotation.style.StyleAlignment
import io.clroot.excel.annotation.style.StyleColor
import io.clroot.excel.excelOf

@Excel
@HeaderStyle(bold = true, backgroundColor = StyleColor.LIGHT_GRAY)
@BodyStyle(alignment = StyleAlignment.CENTER)
data class User(
    @Column("Name", order = 1)
    @HeaderStyle(fontColor = StyleColor.BLUE)
    val name: String,
    @Column("Age", order = 2)
    @BodyStyle(bold = true)
    val age: Int,
    @Column("Email", order = 3)
    val email: String,
)

excelOf(users).writeTo(output)
```

Supported attributes on `@HeaderStyle` and `@BodyStyle`:
- `bold` (default `false`)
- `italic` (default `false`)
- `backgroundColor` (`StyleColor`, default `StyleColor.NONE`)
- `backgroundColorHex` (`String`, e.g., `"#FF5733"`)
- `fontColor` (`StyleColor`, default `StyleColor.NONE`)
- `fontColorHex` (`String`)
- `alignment` (`StyleAlignment`, default `StyleAlignment.NONE`)
- `border` (`StyleBorder`, default `StyleBorder.NONE`)

### ConditionalStyle

Attach dynamic value-based styling using `@ConditionalStyle` and a `ConditionalStyler<T>` implementation with a no-arg constructor:

```kotlin
import io.clroot.excel.CellStyle
import io.clroot.excel.Color
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.annotation.ConditionalStyle
import io.clroot.excel.annotation.ConditionalStyler

class ScoreStyler : ConditionalStyler<Int> {
    override fun style(value: Int?): CellStyle? =
        when {
            value == null -> null
            value >= 90 -> CellStyle(fontColor = Color.GREEN, bold = true)
            value >= 70 -> CellStyle(fontColor = Color.BLUE)
            value < 60 -> CellStyle(fontColor = Color.RED)
            else -> null
        }
}

@Excel
data class Student(
    @Column("Name", order = 1) val name: String,
    @Column("Score", order = 2)
    @ConditionalStyle(ScoreStyler::class)
    val score: Int,
)
```

The generic type `T` of `ConditionalStyler<T>` must match the property type; a runtime type mismatch throws `ExcelConfigurationException`.

### Annotation Style Enums

- **`StyleColor`**: `NONE`, `WHITE`, `BLACK`, `GRAY`, `LIGHT_GRAY`, `RED`, `GREEN`, `BLUE`, `YELLOW`, `ORANGE`
- **`StyleAlignment`**: `NONE`, `LEFT`, `CENTER`, `RIGHT`
- **`StyleBorder`**: `NONE`, `THIN`, `MEDIUM`, `THICK`

### HEX Color Support

Use 6-digit HEX strings (`"#RRGGBB"` or `"RRGGBB"`) when you need colors outside `StyleColor`:

```kotlin
@Excel
@HeaderStyle(backgroundColorHex = "#4A90D9", fontColorHex = "#FFFFFF")
data class CustomStyled(
    @Column("Value", order = 1)
    @BodyStyle(backgroundColorHex = "#F5F5F5")
    val value: String,
)
```

If both an enum color and a HEX color are specified on the same annotation, the HEX color takes precedence.

### Annotation Style Priority

Unlike DSL base styles, annotation styles merge cumulatively (`CellStyle.merge`) from lowest to highest priority:

1. `theme` passed to `excelOf(..., theme = ...)` (lowest)
2. Class-level `@HeaderStyle` / `@BodyStyle`
3. Property-level `@HeaderStyle` / `@BodyStyle`
4. `@ConditionalStyle` (highest)

## Sheet Features

### Header Groups

Create a two-row header where each `headerGroup` merges across its child columns:

```kotlin
excel {
    sheet<Student>("Report") {
        headerGroup("Student Info") {
            column("Name") { it.name }
            column("ID") { it.studentId }
        }
        headerGroup("Scores") {
            column("Math") { it.math }
            column("English") { it.english }
        }
        rows(students)
    }
}.writeTo(output)
```

Rendered layout:

```text
+-------Student Info-------+--------Scores--------+
+----Name----+-----ID------+---Math---+--English--+
|   Alice    |   20241     |    95    |    88     |
```

Columns inside `headerGroup` support plain, inline `style`, and `headerStyle`/`bodyStyle` signatures. Merged group header cells use the global or theme header style.

### Column Width

Columns default to `ColumnWidth.Auto`, which tracks text widths incrementally during streaming:
- CJK, Hangul, and full-width characters count as `2.0` character widths; ASCII characters count as `1.0`.
- Adds `2` characters of padding and clamps between `8` and `100` characters.

Use `N.chars` (`io.clroot.excel.chars`) to fix a column width explicitly:

```kotlin
import io.clroot.excel.chars

sheet<User>("Users") {
    column("Name", width = 20.chars) { it.name }
    column("Description", width = 50.chars) { it.description }
    rows(users)
}
```

### Freeze Panes

Lock top rows and/or left columns while scrolling:

```kotlin
sheet<User>("Users") {
    freezePane(row = 1)           // Freeze the header row
    freezePane(row = 1, col = 1)  // Freeze header row and first column
    column("Name") { it.name }
    column("Age") { it.age }
    rows(users)
}
```

Both `row` and `col` default to `0` and must be non-negative. When using `headerGroup`, pass `freezePane(row = 2)` to freeze both header rows.

### Auto Filter

Enable Excel filter dropdowns across the column headers:

```kotlin
sheet<User>("Users") {
    autoFilter()
    column("Name") { it.name }
    column("Age") { it.age }
    rows(users)
}
```

When `headerGroup` is used, `autoFilter()` attaches to row index `1` (the column header row); otherwise it attaches to row index `0`.

### Alternate Row Styling

Apply zebra-stripe styling to even-indexed data rows (`0, 2, 4, ...`). `alternateRowStyle` merges on top of the column's resolved body style:

```kotlin
excel {
    styles {
        body {
            bold()
            align(Alignment.CENTER)
        }
    }
    sheet<User>("Users") {
        alternateRowStyle {
            backgroundColor(Color.LIGHT_GRAY)
        }
        // Even data rows (0, 2, ...): bold + center + light gray background
        // Odd data rows (1, 3, ...): bold + center
        column("Name") { it.name }
        rows(users)
    }
}.writeTo(output)
```

### Formulas

Write Excel formulas with `formula(...)` from `io.clroot.excel.core.model.formula`. Leading `=` signs are optional and normalized automatically:

```kotlin
import io.clroot.excel.core.model.formula

excel {
    sheet<SummaryRow>("Summary") {
        column("Label") { it.label }
        column("Value") { formula("SUM(B2:B100)") }
        column("Grand Total") { formula("=SUM(Sales!B2:B100)") }
        rows(summaryData)
    }
}.writeTo(output)
```

Excel evaluates formulas when the workbook is opened; formula syntax is not evaluated by `PoiRenderer` at write time.

---

See [DocumentationTest.kt](../excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt) for executable examples verified in CI via `:excel-dsl:test` (JDK 21+).
