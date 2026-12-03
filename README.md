# kotlin-excel-dsl

[한국어](README.ko.md)

Type-safe Kotlin DSL and annotation library for generating and parsing Excel (`.xlsx`) files, backed by Apache POI SXSSF streaming.

## Highlights

- **DSL & Annotation APIs**: Use `@Excel` / `@Column` for straightforward tables or the Kotlin DSL for multi-sheet workbooks, merged header groups, and fine-grained styling.
- **Declarative Styling & Themes**: Apply global, column-level, inline, alternating-row, and value-driven conditional styles, or start from `Theme.Modern`, `Theme.Minimal`, and `Theme.Classic`.
- **Type-Safe Parsing**: Parse spreadsheets back into Kotlin data classes with flexible header matching, aliases, row/workbook validation, and `ParseResult` error collection.
- **Strict Parsing Conversions**: `Int`/`Long` and `Boolean` converters validate exact values rather than silently truncating fractions or coercing invalid strings.
- **Streaming & Auto-Sizing**: Write large datasets (`Sequence.asIterable()`) through Apache POI `SXSSFWorkbook` with style caching and CJK-aware automatic column widths.
- **Excel Formulas**: Embed cell formulas with `formula("SUM(A1:A10)")`.

## Requirements

- **Kotlin**: 2.2.0+
- **JDK**: 21+

## Installation

Add the all-in-one `excel-dsl` dependency from Maven Central (check [Releases](https://github.com/clroot/kotlin-excel-dsl/releases) for the latest version, currently `0.8.0`):

**Gradle (Kotlin DSL)**

```kotlin
dependencies {
    implementation("io.clroot.excel:excel-dsl:0.8.0")
}
```

**Maven**

```xml
<dependency>
    <groupId>io.clroot.excel</groupId>
    <artifactId>excel-dsl</artifactId>
    <version>0.8.0</version>
</dependency>
```

If you only need specific capabilities, you can depend on individual modules instead (`io.clroot.excel:core`, `annotation`, `render`, `parser`, `theme`).

## Quick Start

### 1. Export with the Kotlin DSL

```kotlin
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.render.writeTo
import java.io.FileOutputStream
import java.time.LocalDate

data class User(val name: String, val age: Int, val joinedAt: LocalDate)

val users = listOf(
    User("Alice", 30, LocalDate.of(2024, 1, 15)),
    User("Bob", 25, LocalDate.of(2024, 3, 20)),
)

val document = excel {
    sheet<User>("Users") {
        column("Name") { it.name }
        column("Age") { it.age }
        column("Joined") { it.joinedAt }
        rows(users)
    }
}

FileOutputStream("users.xlsx").use { output ->
    document.writeTo(output)
}
```

### 2. Export with Annotations

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.excelOf
import io.clroot.excel.render.writeTo
import java.io.FileOutputStream
import java.time.LocalDate

@Excel
data class User(
    @Column("Name", order = 1) val name: String,
    @Column("Age", order = 2) val age: Int,
    @Column("Joined", order = 3) val joinedAt: LocalDate,
)

FileOutputStream("users.xlsx").use { output ->
    excelOf(users).writeTo(output)
}
```

### 3. Parse Excel Files

`parseExcel` reads from an `InputStream` without closing it, so wrap streams with `.use`:

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel
import java.io.FileInputStream

@Excel
data class User(
    @Column("Name") val name: String,
    @Column("Email", aliases = ["E-mail"]) val email: String,
)

val result = FileInputStream("users.xlsx").use { input ->
    parseExcel<User>(input)
}

when (result) {
    is ParseResult.Success -> result.data.forEach { println(it) }
    is ParseResult.Failure -> result.errors.forEach { println("${it.rowIndex}: ${it.message}") }
}
```

### 4. Themes, Conditional Styles & Formulas

```kotlin
import io.clroot.excel.Color
import io.clroot.excel.Theme
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.core.dsl.fontColor
import io.clroot.excel.core.model.formula
import io.clroot.excel.render.toByteArray

data class Transaction(val description: String, val amount: Int)
data class SummaryRow(val label: String)

val bytes = excel(theme = Theme.Modern) {
    sheet<Transaction>("Transactions") {
        column("Description") { it.description }
        column("Amount", conditionalStyle = { value: Int? ->
            when {
                value == null -> null
                value < 0 -> fontColor(Color.RED)
                value > 1_000_000 -> fontColor(Color.GREEN)
                else -> null
            }
        }) { it.amount }
        rows(transactions)
    }
    sheet<SummaryRow>("Summary") {
        column("Label") { it.label }
        column("Total") { formula("SUM(Transactions!B2:B100)") }
        rows(listOf(SummaryRow("Grand Total")))
    }
}.toByteArray()
```

## Choosing Between DSL and Annotations

| Capability | Kotlin DSL (`excel { ... }`) | Annotations (`excelOf(...)`) |
|---|---|---|
| Single-sheet export from data classes | Yes | Yes (minimal boilerplate) |
| Multi-sheet workbooks | Yes | Single sheet per call |
| Merged header groups (`headerGroup`) | Yes | No |
| Freeze panes, auto filter, zebra stripes | Yes | No |
| Inline / column / global styling & number formats | Yes | `@HeaderStyle`, `@BodyStyle` (borders, colors, fonts, alignment) |
| Dynamic conditional styling | Lambda per column | `@ConditionalStyle` + `ConditionalStyler<T>` |
| Round-trip parsing (`parseExcel`) | Uses `@Excel` / `@Column` on target type | Shares the same `@Excel` / `@Column` model |

## Documentation

- [Usage Guide](docs/guide.md) — DSL styling, priority rules, themes, annotation styling, header groups, formulas, and sheet options
- [Parsing Guide](docs/parsing.md) — Configuration options, header matching, supported types, strict conversion policy, and validation
- [Error Handling](docs/error-handling.md) — Exception hierarchy, contextual diagnostics, and `ParseResult` / `ParseError` handling
- [Performance & Benchmarks](docs/performance.md) — SXSSF streaming architecture, large-dataset tips, and JMH benchmarks

## Module Structure

```text
kotlin-excel-dsl/
├── excel-dsl/   # Umbrella module re-exporting core APIs (recommended)
├── core/        # Domain models, DSL builders, style definitions, exceptions
├── annotation/  # @Excel, @Column, @HeaderStyle, @BodyStyle, @ConditionalStyle, excelOf
├── render/      # Apache POI SXSSF renderer, style cache, CJK-aware width tracker
├── theme/       # Built-in themes (Modern, Minimal, Classic)
├── parser/      # Annotation-driven Excel parser and validators
└── benchmarks/  # JMH timing and allocation benchmarks (not published)
```

## Development & Executable Examples

The [executable documentation examples](excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt) verify DSL, `Sequence`, styling, annotation, and parsing flows in CI via `:excel-dsl:test` (JDK 21+ required). See [CONTRIBUTING.md](CONTRIBUTING.md) for local build commands, JDK 21/25 setup, ABI checks, and issue/PR conventions.

## License

[MIT License](LICENSE)
