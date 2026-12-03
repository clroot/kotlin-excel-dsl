# 에러 처리

[English](error-handling.md)

`kotlin-excel-dsl`은 설정·렌더링 오류(`ExcelException` 계열 예외)와 셀·행 단위 파싱 오류(`ParseResult.Failure`)를 구분해 다룹니다.

## 목차

- [예외 계층 구조](#예외-계층-구조)
- [컨텍스트 메시지와 힌트](#컨텍스트-메시지와-힌트)
- [파싱 오류 처리](#파싱-오류-처리)
- [예외 처리 패턴](#예외-처리-패턴)

## 예외 계층 구조

```text
RuntimeException
└── ExcelException (기본 예외)
    ├── ExcelConfigurationException
    ├── ExcelDataException
    ├── ExcelWriteException
    ├── ColumnNotFoundException
    ├── StyleException
    └── ExcelParseException (parser 모듈)
```

| 예외 | 모듈 | 발생 상황 |
|---|---|---|
| `ExcelException` | `core` | 라이브러리 모든 예외의 상위 런타임 예외 |
| `ExcelConfigurationException` | `core` | `@Excel` / `@Column` 어노테이션 누락, 주 생성자 없음, `ConditionalStyler<T>` 타입 불일치 |
| `ExcelDataException` | `core` | 데이터 처리 오류 (시트, 1-based 행/열 번호, 헤더, 값 컨텍스트 포함) |
| `ExcelWriteException` | `core` | `PoiRenderer` 렌더링 및 `OutputStream` 쓰기 실패 |
| `ColumnNotFoundException` | `core` | 필수 컬럼 조회 실패 (사용 가능한 컬럼 목록 포함) |
| `StyleException` | `core` | 잘못된 HEX 색상 문자열 등 스타일 변환·적용 오류 |
| `ExcelParseException` | `parser` | `ParseResult.getOrThrow()` 호출 시 발생하며 `errors: List<ParseError>`를 포함 |

참고: `parseExcel`에서 지정한 `sheetName`이 워크북에 없으면 `IllegalArgumentException`이 발생합니다.

## 컨텍스트 메시지와 힌트

설정 오류나 조회 실패 예외는 원인을 바로 파악할 수 있도록 컨텍스트와 수정 힌트를 함께 제공합니다.

```kotlin
// @Excel 어노테이션 누락
excelOf(listOf(NonAnnotatedClass()))
// ExcelConfigurationException: Missing @Excel annotation [class=com.example.NonAnnotatedClass]
// Hint: Add @Excel annotation to your data class: @Excel data class NonAnnotatedClass(...)

// @Column 어노테이션 누락
excelOf(listOf(NoColumnClass()))
// ExcelConfigurationException: No properties annotated with @Column [class=com.example.NoColumnClass]
// Hint: Add @Column annotation to properties. Available properties: name, age
```

## 파싱 오류 처리

`parseExcel`은 셀 변환 실패나 검증 실패 시 예외를 던지는 대신 `ParseResult<T>`를 반환합니다.

```kotlin
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel

val result = inputStream.use { parseExcel<User>(it) }

when (result) {
    is ParseResult.Success -> process(result.data)
    is ParseResult.Failure -> {
        result.errors.forEach { error ->
            // rowIndex는 0부터 시작하며 validateAll 실패 시 -1
            println("row=${error.rowIndex}, column=${error.columnHeader}: ${error.message}")
        }
    }
}
```

`ParseError` 필드:

- `rowIndex: Int` — 0-based Excel 행 인덱스 (`validateAll` 실패 시 `-1`)
- `columnHeader: String?` — 매칭된 `@Column` 헤더 이름 (행/전체 검증 오류는 `null`)
- `message: String` — 변환 또는 검증 실패 사유
- `cause: Throwable?` — 원인 예외 (있는 경우)

예외 기반 흐름이 필요하면 `result.getOrThrow()`를 호출해 `ExcelParseException`의 `errors`를 참조하세요.

`@Excel` 누락이나 존재하지 않는 `sheetName` 같은 구조적 설정 오류는 즉시 예외를 던지며, 헤더 행 누락이나 필수 컬럼 헤더 누락은 `ParseResult.Failure`로 반환됩니다.

## 예외 처리 패턴

라이브러리 오류를 일괄 처리하려면 `ExcelException`을, 원인별로 분기하려면 하위 예외 클래스를 잡으세요.

```kotlin
import io.clroot.excel.ExcelConfigurationException
import io.clroot.excel.ExcelException
import io.clroot.excel.ExcelWriteException
import io.clroot.excel.excelOf
import io.clroot.excel.render.writeTo

try {
    outputStream.use { out ->
        excelOf(data).writeTo(out)
    }
} catch (e: ExcelConfigurationException) {
    // 어노테이션 또는 ConditionalStyler 설정 오류 처리
} catch (e: ExcelWriteException) {
    // 워크북 렌더링 / 출력 스트림 오류 처리
} catch (e: ExcelException) {
    // 그 밖의 라이브러리 예외 공통 처리
}
```
