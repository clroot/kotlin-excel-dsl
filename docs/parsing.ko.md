# 엑셀 파싱 가이드

[English](parsing.md)

내보내기에 사용한 `@Excel`과 `@Column` 어노테이션을 그대로 사용해 `.xlsx` / `.xls` 파일을 타입 안전한 Kotlin 데이터 클래스로 파싱합니다.

## 목차

- [기본 파싱](#기본-파싱)
- [헤더 매칭 및 별칭](#헤더-매칭-및-별칭)
- [파싱 설정](#파싱-설정)
- [설정 옵션](#설정-옵션)
- [지원 타입 및 변환 정책](#지원-타입-및-변환-정책)
  - [기본 지원 타입](#기본-지원-타입)
  - [엄격한 정수 변환](#엄격한-정수-변환)
  - [엄격한 Boolean 변환](#엄격한-boolean-변환)
  - [커스텀 타입 컨버터](#커스텀-타입-컨버터)
- [검증 및 오류 처리 모드](#검증-및-오류-처리-모드)

## 기본 파싱

`parseExcel`은 `InputStream`을 읽기만 하고 **스트림을 닫지 않으므로** 호출 측에서 `.use`로 닫아야 합니다.

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel
import java.io.FileInputStream

@Excel
data class User(
    @Column("이름") val name: String,
    @Column("이메일") val email: String,
)

val result = FileInputStream("users.xlsx").use { input ->
    parseExcel<User>(input)
}

when (result) {
    is ParseResult.Success -> result.data.forEach { println(it) }
    is ParseResult.Failure -> result.errors.forEach { println("${it.rowIndex}: ${it.message}") }
}
```

`ParseResult<T>`는 다음 편의 메서드를 제공합니다.

- `result.getOrThrow()` — 파싱된 `List<T>`를 반환하거나 `errors`를 담은 `ExcelParseException`을 던짐
- `result.getOrNull()` — 성공 시 `List<T>`, 실패 시 `null` 반환
- `result.getOrElse { fallback }` — 실패 시 대체 리스트 반환

대상 클래스에는 `@Excel`과 하나 이상의 `@Column` 프로퍼티, 그리고 이에 대응하는 주 생성자가 있어야 합니다. Nullable 프로퍼티(`String?` 등)는 시트에 해당 헤더가 없거나 셀이 비어 있어도 허용됩니다.

## 헤더 매칭 및 별칭

컬럼은 시트 내 열 순서와 무관하게 헤더 텍스트로 매칭됩니다. 다국어 헤더나 파일 버전별 헤더 차이를 수용하려면 `@Column`의 `aliases`를 지정하세요.

```kotlin
@Excel
data class User(
    @Column("이름", aliases = ["Name", "성명"]) val name: String,
    @Column("이메일", aliases = ["Email", "E-mail"]) val email: String,
)
```

`headerMatching`으로 두 가지 매칭 전략을 선택할 수 있습니다.

- `HeaderMatching.FLEXIBLE` (기본값) — 앞뒤 공백 제거, 연속 공백을 단일 공백으로 정규화, 대소문자 무시 비교
- `HeaderMatching.EXACT` — 대소문자와 공백까지 정확히 일치해야 매칭

필수(non-nullable) `@Column` 헤더가 `headerRow`에 없으면 데이터 행을 읽지 않고 `ParseResult.Failure`를 반환합니다.

## 파싱 설정

시트 지정, 헤더 매칭, 데이터 정규화, 검증, 커스텀 컨버터를 설정 블록으로 구성합니다.

```kotlin
import io.clroot.excel.parser.HeaderMatching
import io.clroot.excel.parser.OnError
import io.clroot.excel.parser.parseExcel
import java.math.BigDecimal

data class Money(val amount: BigDecimal)

val result = inputStream.use { input ->
    parseExcel<User>(input) {
        // 시트 및 헤더 행 선택
        sheetName = "사용자"   // null이 아니면 sheetIndex보다 우선
        headerRow = 1          // 0부터 시작하는 행 인덱스

        // 헤더 매칭 및 오류 수집 전략
        headerMatching = HeaderMatching.FLEXIBLE
        onError = OnError.COLLECT

        // 데이터 정규화
        skipEmptyRows = true
        trimWhitespace = true
        treatBlankAsNull = true

        // 커스텀 타입 컨버터
        converter<Money> { value -> Money(BigDecimal(value.toString())) }

        // 행 단위 및 전체 데이터 검증
        validateRow { user ->
            require(user.email.contains("@")) { "잘못된 이메일 형식: ${user.email}" }
        }
        validateAll { users ->
            val duplicates = users.groupBy { it.email }.filter { it.value.size > 1 }
            require(duplicates.isEmpty()) { "중복 이메일: ${duplicates.keys}" }
        }
    }
}
```

## 설정 옵션

| 옵션 | 타입 | 기본값 | 설명 |
|---|---|---|---|
| `sheetIndex` | `Int` | `0` | 읽을 시트 인덱스 (0부터 시작) |
| `sheetName` | `String?` | `null` | 읽을 시트 이름 (설정 시 `sheetIndex`보다 우선하며, 시트가 없으면 `IllegalArgumentException` 발생) |
| `headerRow` | `Int` | `0` | 헤더 행 인덱스 (0부터 시작) |
| `headerMatching` | `HeaderMatching` | `FLEXIBLE` | `FLEXIBLE` 또는 `EXACT` |
| `onError` | `OnError` | `COLLECT` | `COLLECT`(전체 오류 수집) 또는 `FAIL_FAST`(첫 오류에서 중단) |
| `skipEmptyRows` | `Boolean` | `true` | 모든 셀이 비어 있는 행 건너뛰기 |
| `trimWhitespace` | `Boolean` | `true` | 문자열 셀 값의 앞뒤 공백 제거 |
| `treatBlankAsNull` | `Boolean` | `true` | 공백 문자열을 `null`로 처리 (non-nullable 프로퍼티면 오류) |

## 지원 타입 및 변환 정책

### 기본 지원 타입

| 대상 타입 | 허용되는 셀 입력 |
|---|---|
| `String` | 문자열 셀, 불리언, 숫자 셀 (`42.0`처럼 소수부가 0인 정수는 `"42"`로 변환) |
| `Int`, `Long` | 숫자 셀 또는 대상 범위 내의 정확한 정수를 나타내는 숫자 문자열 |
| `Double`, `Float` | 숫자 셀 또는 숫자 문자열 |
| `Boolean` | 네이티브 불리언 셀, 대소문자 무관 `"true"` / `"false"`, 숫자 `0` / `1` |
| `BigDecimal` | 숫자 셀 또는 소수 문자열 |
| `LocalDate` | Excel 날짜 서식 셀, 숫자형 Excel 일련 날짜, ISO-8601 문자열 (`yyyy-MM-dd`) |
| `LocalDateTime` | Excel 날짜 서식 셀, 숫자형 Excel 일련 날짜·시간, ISO-8601 문자열 (`yyyy-MM-ddTHH:mm:ss`) |

수식 셀은 파일에 캐시된 계산 결과(`STRING`, `NUMERIC`, `BOOLEAN`)를 읽습니다.

### 엄격한 정수 변환

기본 `Int` / `Long` 컨버터는 문자열을 `Double`로 거치지 않고 `BigDecimal`로 직접 파싱합니다.

- 값은 수학적으로 정수여야 하며 대상 타입 범위(`Int.MIN_VALUE..Int.MAX_VALUE` 또는 `Long.MIN_VALUE..Long.MAX_VALUE`) 안에 있어야 합니다.
- `"42.0"`, `"4.2e1"`처럼 소수부가 0인 표기는 허용됩니다.
- 소수 부분이 있는 값(`"12.5"`), 범위 초과, `NaN`, `Infinity`는 변환에 실패해 `ParseError`로 기록됩니다.
- Excel 숫자 셀은 저장된 `Double` 값을 기준으로 검증하므로, Excel에서 $2^{53}$보다 큰 정수를 숫자로 저장할 때 이미 손실된 정밀도는 복구할 수 없습니다. 큰 정수 식별자는 텍스트 셀로 저장하세요.

### 엄격한 Boolean 변환

기본 `Boolean` 컨버터는 다음 입력만 허용합니다.

- Excel 네이티브 불리언 셀 (`TRUE` / `FALSE`)
- 대소문자를 구분하지 않는 `"true"` / `"false"` 문자열
- 숫자 `0` 또는 `1`

`"0"` / `"1"` 문자열, `"yes"`, 그 밖의 숫자나 임의 문자열은 변환에 실패해 `ParseError`를 생성합니다.

### 커스텀 타입 컨버터

`converter<T> { rawValue -> ... }`로 사용자 정의 변환기를 등록할 수 있습니다.

```kotlin
data class Money(val amount: BigDecimal)

val result = inputStream.use { input ->
    parseExcel<Product>(input) {
        converter<Money> { value -> Money(BigDecimal(value.toString())) }
    }
}
```

커스텀 컨버터는 기본 컨버터보다 우선 적용되며, `trimWhitespace`나 `treatBlankAsNull` 처리 전의 **원본 POI 셀 값**을 인자로 받습니다.

기본 타입에 대한 커스텀 컨버터를 등록해 소수 절사나 `"1"` / `"Y"` 허용 같은 정책을 명시적으로 적용할 수도 있습니다.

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

## 검증 및 오류 처리 모드

- **`validateRow { item -> ... }`**: 각 행이 `T`로 변환된 직후 실행됩니다. `require(...)` 등에서 예외가 발생하면 해당 0-based `rowIndex`와 함께 `ParseError`가 기록됩니다.
- **`validateAll { items -> ... }`**: 모든 행 파싱이 끝난 뒤 **행 변환·행 검증 오류가 하나도 없을 때만** 실행됩니다. `validateAll` 실패 시 `ParseError`의 `rowIndex`는 `-1`입니다.
- **`OnError.COLLECT`** (기본값): 모든 행을 끝까지 처리해 누적된 오류를 `ParseResult.Failure`로 반환합니다.
- **`OnError.FAIL_FAST`**: 오류가 발생한 첫 행에서 즉시 중단하고 `ParseResult.Failure`를 반환합니다.

---

DSL·`Sequence`·스타일링·어노테이션·파싱을 검증하는 실행 가능한 예제는 [DocumentationTest.kt](../excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt)에서 확인할 수 있으며 CI의 `:excel-dsl:test`로 검증합니다(JDK 21+ 필요).
