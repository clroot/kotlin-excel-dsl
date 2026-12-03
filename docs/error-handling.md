# Error Handling

[한국어](error-handling.ko.md)

`kotlin-excel-dsl` separates configuration/rendering failures (thrown as `ExcelException` subclasses) from cell-level and row-level parsing failures (returned in `ParseResult.Failure`).

## Table of Contents

- [Exception Hierarchy](#exception-hierarchy)
- [Contextual Error Messages and Hints](#contextual-error-messages-and-hints)
- [Handling Parse Errors](#handling-parse-errors)
- [Catching Exceptions](#catching-exceptions)

## Exception Hierarchy

```text
RuntimeException
└── ExcelException (base)
    ├── ExcelConfigurationException
    ├── ExcelDataException
    ├── ExcelWriteException
    ├── ColumnNotFoundException
    ├── StyleException
    └── ExcelParseException (parser module)
```

| Exception | Module | When it occurs |
|---|---|---|
| `ExcelException` | `core` | Base runtime exception for all library exceptions |
| `ExcelConfigurationException` | `core` | Missing `@Excel` or `@Column` annotations, missing primary constructor, or `ConditionalStyler<T>` type mismatch |
| `ExcelDataException` | `core` | Invalid data encountered during processing (includes sheet, 1-based row/column, header, and value context) |
| `ExcelWriteException` | `core` | I/O or Apache POI failures while rendering via `PoiRenderer` |
| `ColumnNotFoundException` | `core` | Required column lookup failure (includes available columns list) |
| `StyleException` | `core` | Style conversion or application error (such as invalid HEX color strings) |
| `ExcelParseException` | `parser` | Thrown by `ParseResult.getOrThrow()`, carrying `errors: List<ParseError>` |

Note: requesting a non-existent `sheetName` in `parseExcel` throws `IllegalArgumentException`.

## Contextual Error Messages and Hints

Configuration and lookup exceptions include structured context and corrective hints:

```kotlin
// Missing @Excel annotation
excelOf(listOf(NonAnnotatedClass()))
// ExcelConfigurationException: Missing @Excel annotation [class=com.example.NonAnnotatedClass]
// Hint: Add @Excel annotation to your data class: @Excel data class NonAnnotatedClass(...)

// Missing @Column annotations
excelOf(listOf(NoColumnClass()))
// ExcelConfigurationException: No properties annotated with @Column [class=com.example.NoColumnClass]
// Hint: Add @Column annotation to properties. Available properties: name, age
```

## Handling Parse Errors

`parseExcel` returns `ParseResult<T>` rather than throwing on cell conversion or validator failures:

```kotlin
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel

val result = inputStream.use { parseExcel<User>(it) }

when (result) {
    is ParseResult.Success -> process(result.data)
    is ParseResult.Failure -> {
        result.errors.forEach { error ->
            // rowIndex is 0-based (-1 for validateAll failures)
            println("row=${error.rowIndex}, column=${error.columnHeader}: ${error.message}")
        }
    }
}
```

Each `ParseError` exposes:

- `rowIndex: Int` — 0-based Excel row index (`-1` when emitted by `validateAll`)
- `columnHeader: String?` — matched `@Column` header name, or `null` for row-level/whole-workbook failures
- `message: String` — human-readable description of the conversion or validation failure
- `cause: Throwable?` — underlying exception when available

If you prefer exception-based control flow, call `result.getOrThrow()` and catch `ExcelParseException` to inspect `e.errors`.

Note that structural configuration problems (such as a missing `@Excel` annotation or a missing `sheetName`) throw immediately instead of returning `ParseResult.Failure`, whereas a missing header row or missing required column header returns `ParseResult.Failure`.

## Catching Exceptions

Catch `ExcelException` to handle all library exceptions uniformly, or catch specific subclasses when you want tailored recovery:

```kotlin
import io.clroot.excel.ExcelConfigurationException
import io.clroot.excel.ExcelException
import io.clroot.excel.ExcelWriteException
import io.clroot.excel.excelOf
import io.clroot.excel.parser.ExcelParseException
import io.clroot.excel.render.writeTo

try {
    outputStream.use { out ->
        excelOf(data).writeTo(out)
    }
} catch (e: ExcelConfigurationException) {
    // Handle annotation or styler configuration mistakes
} catch (e: ExcelWriteException) {
    // Handle workbook rendering / output stream failures
} catch (e: ExcelException) {
    // Fallback for any other library exception
}
```
