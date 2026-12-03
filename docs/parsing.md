# Parsing Excel Files

[한국어](parsing.ko.md)

Parse `.xlsx` or `.xls` workbooks into type-safe Kotlin data classes using the same `@Excel` and `@Column` annotations used for exporting.

## Table of Contents

- [Basic Parsing](#basic-parsing)
- [Header Matching and Aliases](#header-matching-and-aliases)
- [Parse Configuration](#parse-configuration)
- [Configuration Options](#configuration-options)
- [Supported Types and Conversion Policy](#supported-types-and-conversion-policy)
  - [Built-In Types](#built-in-types)
  - [Strict Integer Conversion](#strict-integer-conversion)
  - [Strict Boolean Conversion](#strict-boolean-conversion)
  - [Custom Type Converters](#custom-type-converters)
- [Validation and Error Modes](#validation-and-error-modes)

## Basic Parsing

`parseExcel` reads from an `InputStream` and **does not close the stream**, so always manage the stream with `.use`:

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel
import java.io.FileInputStream

@Excel
data class User(
    @Column("Name") val name: String,
    @Column("Email") val email: String,
)

val result = FileInputStream("users.xlsx").use { input ->
    parseExcel<User>(input)
}

when (result) {
    is ParseResult.Success -> result.data.forEach { println(it) }
    is ParseResult.Failure -> result.errors.forEach { println("${it.rowIndex}: ${it.message}") }
}
```

`ParseResult<T>` also provides convenience accessors:

- `result.getOrThrow()` — returns `List<T>` or throws `ExcelParseException` carrying `errors`
- `result.getOrNull()` — returns `List<T>` or `null`
- `result.getOrElse { fallback }` — returns `List<T>` or computes a fallback list

The target class must be annotated with `@Excel`, have at least one `@Column` property, and provide a primary constructor matching those properties. Nullable properties (`String?`, etc.) are treated as optional if their column is missing from the sheet or if the cell is empty.

## Header Matching and Aliases

Columns are matched by header text regardless of column order in the spreadsheet. Use `aliases` on `@Column` to accept alternative header names across locales or file versions:

```kotlin
@Excel
data class User(
    @Column("Name", aliases = ["Full Name", "이름"]) val name: String,
    @Column("Email", aliases = ["E-mail", "이메일"]) val email: String,
)
```

Two header matching modes are available via `headerMatching`:

- `HeaderMatching.FLEXIBLE` (default) — trims leading/trailing whitespace, collapses consecutive whitespace to a single space, and compares case-insensitively.
- `HeaderMatching.EXACT` — requires an exact character-for-character match (case-sensitive).

If a non-nullable `@Column` header is missing from `headerRow`, `parseExcel` returns `ParseResult.Failure` without reading data rows.

## Parse Configuration

Pass a configuration block to customize sheet selection, header matching, data normalization, validation, and converters:

```kotlin
import io.clroot.excel.parser.HeaderMatching
import io.clroot.excel.parser.OnError
import io.clroot.excel.parser.parseExcel
import java.math.BigDecimal

data class Money(val amount: BigDecimal)

val result = inputStream.use { input ->
    parseExcel<User>(input) {
        // Sheet and header selection
        sheetName = "Users"   // overrides sheetIndex when non-null
        headerRow = 1         // 0-based row index

        // Header matching & error handling
        headerMatching = HeaderMatching.FLEXIBLE
        onError = OnError.COLLECT

        // Value normalization
        skipEmptyRows = true
        trimWhitespace = true
        treatBlankAsNull = true

        // Custom converter
        converter<Money> { value -> Money(BigDecimal(value.toString())) }

        // Row-level and workbook-level validation
        validateRow { user ->
            require(user.email.contains("@")) { "Invalid email: ${user.email}" }
        }
        validateAll { users ->
            val duplicates = users.groupBy { it.email }.filter { it.value.size > 1 }
            require(duplicates.isEmpty()) { "Duplicate emails: ${duplicates.keys}" }
        }
    }
}
```

## Configuration Options

| Option | Type | Default | Description |
|---|---|---|---|
| `sheetIndex` | `Int` | `0` | 0-based sheet index to read |
| `sheetName` | `String?` | `null` | Sheet name to read; overrides `sheetIndex` when set (throws `IllegalArgumentException` if not found) |
| `headerRow` | `Int` | `0` | 0-based index of the header row |
| `headerMatching` | `HeaderMatching` | `FLEXIBLE` | `FLEXIBLE` or `EXACT` header matching |
| `onError` | `OnError` | `COLLECT` | `COLLECT` all errors or `FAIL_FAST` at the first error |
| `skipEmptyRows` | `Boolean` | `true` | Skip rows where all cells are blank |
| `trimWhitespace` | `Boolean` | `true` | Trim leading and trailing whitespace from string cell values |
| `treatBlankAsNull` | `Boolean` | `true` | Treat blank strings as `null` (fails on non-nullable properties) |

## Supported Types and Conversion Policy

### Built-In Types

| Target type | Accepted cell sources |
|---|---|
| `String` | String cells, booleans, or numeric cells (exact whole doubles format without `.0`, e.g., `42.0` → `"42"`) |
| `Int`, `Long` | Numeric cells or numeric strings with exact integral values in target range |
| `Double`, `Float` | Numeric cells or numeric strings |
| `Boolean` | Native boolean cells, `"true"` / `"false"` (case-insensitive), or numeric `0` / `1` |
| `BigDecimal` | Numeric cells or decimal strings |
| `LocalDate` | Excel date-formatted cells, numeric Excel serial dates, or ISO-8601 strings (`yyyy-MM-dd`) |
| `LocalDateTime` | Excel date-formatted cells, numeric Excel serial date-times, or ISO-8601 strings (`yyyy-MM-ddTHH:mm:ss`) |

For formula cells, `parseExcel` reads the **cached formula result** (`STRING`, `NUMERIC`, or `BOOLEAN`) stored in the workbook.

### Strict Integer Conversion

Built-in `Int` and `Long` converters parse text directly via `BigDecimal` rather than going through `Double`:

- Values must be mathematically integral and within the target type's range (`Int.MIN_VALUE..Int.MAX_VALUE` or `Long.MIN_VALUE..Long.MAX_VALUE`).
- Whole decimal and exponent forms such as `"42.0"` and `"4.2e1"` are accepted.
- Fractional values (`"12.5"`), range overflow, `NaN`, and `Infinity` fail conversion and produce a `ParseError`.
- Numeric Excel cells are validated from their stored `Double` value; precision already lost when Excel saved a number larger than $2^{53}$ cannot be recovered. Store large integer identifiers as text cells.

### Strict Boolean Conversion

Built-in `Boolean` conversion accepts only:

- Native Excel boolean cells (`TRUE` / `FALSE`)
- Case-insensitive `"true"` / `"false"` strings
- Numeric `0` or `1`

Strings such as `"0"` / `"1"`, `"yes"`, other numbers, and unrecognized strings fail conversion with a `ParseError`.

### Custom Type Converters

Register converters with `converter<T> { rawValue -> ... }`:

```kotlin
data class Money(val amount: BigDecimal)

val result = inputStream.use { input ->
    parseExcel<Product>(input) {
        converter<Money> { value -> Money(BigDecimal(value.toString())) }
    }
}
```

Custom converters take precedence over built-in converters and receive the **raw POI cell value** before `trimWhitespace` or `treatBlankAsNull` null/blank checks run.

You can also register a custom converter for a built-in type when you intentionally need permissive or domain-specific coercion (for example, truncating decimals or accepting `"Y"` / `"1"` as booleans):

```kotlin
parseExcel<MyRow>(input) {
    converter<Int> { value -> value.toString().toDouble().toInt() }
    converter<Boolean> { value ->
        when (value) {
            is Boolean -> value
            is Number -> value.toInt() != 0
            else -> value.toString().trim().lowercase() in setOf("true", "1", "y", "yes")
        }
    }
}
```

## Validation and Error Modes

- **`validateRow { item -> ... }`**: Runs after each row is converted into `T`. Throwing any exception (such as `require(...)` or `check(...)`) records a `ParseError` with the 0-based `rowIndex`.
- **`validateAll { items -> ... }`**: Runs once after all rows finish, **only if no row conversion or row validation errors occurred**. Failures from `validateAll` produce a `ParseError` with `rowIndex = -1`.
- **`OnError.COLLECT`** (default): Continues through all rows and returns every error in `ParseResult.Failure`.
- **`OnError.FAIL_FAST`**: Stops and returns `ParseResult.Failure` immediately on the first failing row.

---

See [DocumentationTest.kt](../excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt) for executable examples verified in CI via `:excel-dsl:test` (JDK 21+).
