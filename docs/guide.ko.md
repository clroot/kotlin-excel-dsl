# 사용 가이드

[English](guide.md)

이 가이드는 `kotlin-excel-dsl`에서 워크북 구성, DSL·어노테이션 스타일링, 테마, 시트 기능을 사용하는 방법을 설명합니다.

## 목차

- [패키지 및 임포트](#패키지-및-임포트)
- [DSL로 워크북 만들기](#dsl로-워크북-만들기)
  - [시트, 컬럼, 데이터 소스](#시트-컬럼-데이터-소스)
  - [지원하는 셀 값 타입](#지원하는-셀-값-타입)
  - [숫자 서식](#숫자-서식)
  - [다중 시트 워크북](#다중-시트-워크북)
  - [출력 및 커스텀 렌더러](#출력-및-커스텀-렌더러)
- [DSL 스타일링](#dsl-스타일링)
  - [스타일 속성](#스타일-속성)
  - [전역 스타일](#전역-스타일)
  - [컬럼별 스타일](#컬럼별-스타일)
  - [인라인 컬럼 스타일](#인라인-컬럼-스타일)
  - [헤더·본문 분리 스타일](#헤더본문-분리-스타일)
  - [조건부 스타일](#조건부-스타일)
  - [스타일 결정 및 우선순위](#스타일-결정-및-우선순위)
- [테마](#테마)
  - [기본 제공 테마](#기본-제공-테마)
  - [커스텀 테마](#커스텀-테마)
- [어노테이션 기반 내보내기 및 스타일링](#어노테이션-기반-내보내기-및-스타일링)
  - [기본 어노테이션 내보내기](#기본-어노테이션-내보내기)
  - [HeaderStyle과 BodyStyle](#headerstyle과-bodystyle)
  - [ConditionalStyle](#conditionalstyle)
  - [어노테이션 스타일 열거형](#어노테이션-스타일-열거형)
  - [HEX 색상 지원](#hex-색상-지원)
  - [어노테이션 스타일 우선순위](#어노테이션-스타일-우선순위)
- [시트 기능](#시트-기능)
  - [헤더 그룹](#헤더-그룹)
  - [컬럼 너비](#컬럼-너비)
  - [틀 고정](#틀-고정)
  - [자동 필터](#자동-필터)
  - [줄무늬 행 스타일](#줄무늬-행-스타일)
  - [수식](#수식)

## 패키지 및 임포트

`io.clroot.excel:excel-dsl` 통합 모듈을 사용하면 주요 심볼이 최상위 `io.clroot.excel` 패키지에서 재내보내기됩니다.

- `excel`, `excelOf`, `writeTo`
- `Excel`, `Column`
- `ExcelDocument`, `Sheet`, `ColumnDefinition`, `ColumnWidth`, `HeaderGroup`, `chars`, `auto`
- `CellStyle`, `Color`, `Alignment`, `BorderStyle`, `ColumnStyleConfig`, `Theme`
- 핵심 예외 클래스 (`ExcelException`, `ExcelConfigurationException`, `ExcelDataException`, `ExcelWriteException`, `ColumnNotFoundException`, `StyleException`)

그 외 모듈별 세부 API는 각 패키지에서 임포트합니다.

- `io.clroot.excel.render.*` — `toByteArray`, `PoiRenderer`, `ExcelRenderer`, `writeTo(output, renderer)` 오버로드
- `io.clroot.excel.core.model.formula` — `formula(...)` 함수
- `io.clroot.excel.core.dsl.*` — `fontColor(...)`, `backgroundColor(...)`, `ExcelTheme`
- `io.clroot.excel.annotation.*`, `io.clroot.excel.annotation.style.*` — `@HeaderStyle`, `@BodyStyle`, `@ConditionalStyle`, `ConditionalStyler`, `StyleColor`, `StyleAlignment`, `StyleBorder`
- `io.clroot.excel.parser.*` — `parseExcel`, `ParseResult`, `ParseConfig`, `HeaderMatching`, `OnError`, `ParseError`, `ExcelParseException`

## DSL로 워크북 만들기

### 시트, 컬럼, 데이터 소스

`excel { ... }` 블록 안에 시트와 컬럼, 데이터 소스를 선언합니다.

```kotlin
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.render.writeTo
import java.io.FileOutputStream

data class User(val name: String, val age: Int)

val document = excel {
    sheet<User>("사용자") {
        column("이름") { it.name }
        column("나이") { it.age }
        rows(users)
    }
}

FileOutputStream("users.xlsx").use { output ->
    document.writeTo(output)
}
```

`rows`는 모든 `Iterable<T>`를 받습니다. 대용량 데이터는 `Sequence<T>`를 `asIterable()`로 넘기면 중간 리스트를 만들지 않고 스트리밍합니다.

### 지원하는 셀 값 타입

`PoiRenderer`는 컬럼 추출기가 반환하는 런타임 값의 타입에 따라 셀을 기록합니다.

| 값 타입 | 렌더링되는 Excel 셀 표현 |
|---|---|
| `null` | 빈 셀 (`blank`) |
| `String` | 문자열 셀 |
| `Number` | 숫자 셀 (`toDouble()`) |
| `Boolean` | 불리언 셀 |
| `LocalDate` | 날짜 셀 (`"yyyy-mm-dd"` 서식 자동 적용) |
| `LocalDateTime` | 날짜·시간 셀 (`"yyyy-mm-dd hh:mm:ss"` 서식 자동 적용) |
| `Formula` | Excel 수식 셀 (`formula(...)` 사용) |
| 기타 타입 | `value.toString()` 문자열 셀 |

### 숫자 서식

렌더링 시 숫자 서식은 스타일 블록 안의 `numberFormat(...)`으로 지정합니다.

```kotlin
sheet<Product>("상품") {
    column("가격", bodyStyle = { numberFormat("#,##0") }) { it.price }
    column("할인율", bodyStyle = { numberFormat("0.0%") }) { it.rate }
    rows(products)
}
```

### 다중 시트 워크북

`excel { ... }` 안에 `sheet<T>("...")` 블록을 여러 개 둘 수 있습니다.

```kotlin
excel {
    sheet<Product>("상품") {
        column("상품명") { it.name }
        column("가격") { it.price }
        rows(products)
    }
    sheet<Order>("주문") {
        column("주문번호") { it.id }
        column("금액") { it.amount }
        rows(orders)
    }
}.writeTo(output)
```

### 출력 및 커스텀 렌더러

`ExcelDocument`는 두 가지 출력 확장 함수를 제공합니다.

- `document.writeTo(output)` — `PoiRenderer()`로 `OutputStream`에 직접 스트리밍
- `document.toByteArray()` — 메모리 상의 `ByteArray`로 렌더링

Apache POI SXSSF의 메모리 윈도우 크기(기본 `100`행)를 조정하거나 커스텀 `ExcelRenderer`를 쓰려면 `renderer` 인자를 전달합니다.

```kotlin
import io.clroot.excel.render.PoiRenderer
import io.clroot.excel.render.writeTo

document.writeTo(output, PoiRenderer(rowAccessWindowSize = 200))
```

## DSL 스타일링

### 스타일 속성

`CellStyleBuilder` 블록(`header`, `body`, `style`, `headerStyle`, `bodyStyle`, `alternateRowStyle`)에서 다음 속성을 설정합니다.

| 메서드 | 타입 | 설명 |
|---|---|---|
| `backgroundColor(color)` | `Color` | 배경색 (`Color(r, g, b)` 또는 상수 `WHITE`, `BLACK`, `GRAY`, `LIGHT_GRAY`, `RED`, `GREEN`, `BLUE`) |
| `fontColor(color)` | `Color` | 글꼴 색 |
| `bold()` | — | 굵은 글꼴 |
| `italic()` | — | 기울임꼴 |
| `align(alignment)` | `Alignment` | 가로 정렬 (`LEFT`, `CENTER`, `RIGHT`) |
| `border(style)` | `BorderStyle` | 네 방향 테두리 (`NONE`, `THIN`, `MEDIUM`, `THICK`) |
| `numberFormat(format)` | `String` | Excel 서식 패턴 (예: `"#,##0"`, `"#,##0.00"`, `"0%"`) |

### 전역 스타일

문서 내 모든 시트의 헤더와 본문 셀에 기본 스타일을 적용합니다.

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
    sheet<User>("사용자") {
        column("이름") { it.name }
        column("나이") { it.age }
        rows(users)
    }
}.writeTo(output)
```

### 컬럼별 스타일

`styles` 블록에서 헤더 이름으로 특정 컬럼의 헤더·본문 스타일을 지정합니다.

```kotlin
excel {
    styles {
        header {
            backgroundColor(Color.GRAY)
            bold()
        }
        column("가격") {
            header {
                backgroundColor(Color.BLUE)
            }
            body {
                align(Alignment.RIGHT)
                numberFormat("#,##0")
            }
        }
    }
    sheet<Product>("상품") {
        column("상품명") { it.name }
        column("가격") { it.price }
        rows(products)
    }
}.writeTo(output)
```

### 인라인 컬럼 스타일

컬럼 정의 시 본문 스타일을 바로 지정할 수 있습니다.

```kotlin
excel {
    sheet<Product>("상품") {
        column("상품명") { it.name }
        column("가격", style = { align(Alignment.RIGHT); bold() }) { it.price }
        rows(products)
    }
}.writeTo(output)
```

### 헤더·본문 분리 스타일

`headerStyle`과 `bodyStyle`을 컬럼에 각각 지정합니다.

```kotlin
excel {
    sheet<Product>("상품") {
        column("상품명") { it.name }
        column(
            "가격",
            headerStyle = { backgroundColor(Color.BLUE); fontColor(Color.WHITE); bold() },
            bodyStyle = { align(Alignment.RIGHT); numberFormat("#,##0") },
        ) { it.price }
        rows(products)
    }
}.writeTo(output)
```

### 조건부 스타일

렌더링 시 셀 값에 따라 동적으로 `CellStyle`을 반환합니다.

```kotlin
import io.clroot.excel.Color
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.core.dsl.fontColor

excel {
    sheet<Transaction>("거래내역") {
        column("내역") { it.description }
        column(
            "금액",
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

`bodyStyle`과 `conditionalStyle`을 함께 쓰면, 조건부 스타일이 본문 스타일 위에 병합됩니다.

```kotlin
column(
    "금액",
    bodyStyle = { bold(); align(Alignment.RIGHT) },
    conditionalStyle = { value: Int? ->
        if (value != null && value < 0) fontColor(Color.RED) else null
    },
) { it.amount }
// 음수 셀: 굵게 + 오른쪽 정렬 + 빨간 글씨
// 0 이상 셀: 굵게 + 오른쪽 정렬
```

`io.clroot.excel.core.dsl` 패키지에서 제공하는 편의 함수:
- `fontColor(Color)` — 글꼴 색만 설정한 `CellStyle` 반환
- `backgroundColor(Color)` — 배경색만 설정한 `CellStyle` 반환

### 스타일 결정 및 우선순위

렌더러는 다음 두 단계로 최종 스타일을 계산합니다.

1. **기본 스타일 선택** (상위 단계가 존재하면 하위 단계를 대체, 병합하지 않음):
   - **헤더**: 인라인 `headerStyle` → `styles { column(이름) { header { ... } } }` → 전역 `styles { header { ... } }` (전역 헤더가 없으면 `theme.headerStyle`). 그룹 헤더는 항상 전역 또는 테마 헤더 스타일을 사용합니다.
   - **본문**: 인라인 `style` / `bodyStyle` → `styles { column(이름) { body { ... } } }` → 전역 `styles { body { ... } }` (전역 본문이 없으면 `theme.bodyStyle`).
2. **덧씌우기 병합** (선택된 기본 본문 스타일 위에 `CellStyle.merge`로 누적 병합하며, `null`이 아닌 속성이 덮어쓰고 `bold`·`italic`은 OR 연산):
   - `alternateRowStyle` — 짝수 인덱스 데이터 행(`0, 2, 4, ...`)에 병합
   - `conditionalStyle` — 가장 마지막에 병합 (최우선 적용)
   - **날짜 자동 서식** — `LocalDate`(`"yyyy-mm-dd"`), `LocalDateTime`(`"yyyy-mm-dd hh:mm:ss"`) 셀에 `numberFormat` 적용

## 테마

### 기본 제공 테마

`excel(theme = ...)` 또는 `excelOf(data, theme = ...)`에 `Theme`을 전달합니다.

```kotlin
import io.clroot.excel.Theme
import io.clroot.excel.core.dsl.excel

excel(theme = Theme.Modern) {
    sheet<User>("사용자") {
        column("이름") { it.name }
        column("나이") { it.age }
        rows(users)
    }
}.writeTo(output)
```

| 테마 | 헤더 스타일 | 본문 스타일 |
|---|---|---|
| `Theme.Modern` | `Color(59, 89, 152)` 파란 배경, 흰색 굵은 가운데 정렬, 얇은 테두리 | 얇은 테두리 |
| `Theme.Minimal` | 굵은 왼쪽 정렬, 얇은 테두리, 배경색 없음 | 테두리 없음 |
| `Theme.Classic` | 밝은 회색 배경, 검은색 굵은 가운데 정렬, 중간 두께 테두리 | 얇은 테두리 |

### 커스텀 테마

`io.clroot.excel.theme.Theme` 또는 `io.clroot.excel.core.dsl.ExcelTheme`을 구현해 공통 테마를 만들 수 있습니다.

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

## 어노테이션 기반 내보내기 및 스타일링

### 기본 어노테이션 내보내기

클래스에 `@Excel`, 프로퍼티에 `@Column`을 붙여 시트를 생성합니다.

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.excelOf

@Excel
data class User(
    @Column("이름", width = 20, order = 1) val name: String,
    @Column("나이", order = 2) val age: Int,
)

excelOf(users, sheetName = "사용자", theme = Theme.Modern).writeTo(output)
```

`@Column` 매개변수:
- `header` — 컬럼 헤더 이름 (필수)
- `width` — 고정 글자 수 너비 (`0`이면 자동 계산)
- `format` — 컬럼 정의에 저장되는 선택적 서식 메타데이터
- `order` — 컬럼 정렬 순서 (작은 값이 앞; 기본값 `Int.MAX_VALUE`)
- `aliases` — 파싱 시 허용할 대체 헤더 이름 목록

### HeaderStyle과 BodyStyle

`@HeaderStyle`, `@BodyStyle`을 클래스 레벨(전체 컬럼) 또는 프로퍼티 레벨(개별 컬럼)에 적용할 수 있습니다.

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
    @Column("이름", order = 1)
    @HeaderStyle(fontColor = StyleColor.BLUE)
    val name: String,
    @Column("나이", order = 2)
    @BodyStyle(bold = true)
    val age: Int,
    @Column("이메일", order = 3)
    val email: String,
)

excelOf(users).writeTo(output)
```

`@HeaderStyle`, `@BodyStyle` 속성:
- `bold` (기본 `false`)
- `italic` (기본 `false`)
- `backgroundColor` (`StyleColor`, 기본 `StyleColor.NONE`)
- `backgroundColorHex` (`String`, 예: `"#FF5733"`)
- `fontColor` (`StyleColor`, 기본 `StyleColor.NONE`)
- `fontColorHex` (`String`)
- `alignment` (`StyleAlignment`, 기본 `StyleAlignment.NONE`)
- `border` (`StyleBorder`, 기본 `StyleBorder.NONE`)

### ConditionalStyle

기본 생성자가 있는 `ConditionalStyler<T>` 구현체를 `@ConditionalStyle`로 연결합니다.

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
    @Column("이름", order = 1) val name: String,
    @Column("점수", order = 2)
    @ConditionalStyle(ScoreStyler::class)
    val score: Int,
)
```

`ConditionalStyler<T>`의 제네릭 타입 `T`가 프로퍼티 타입과 다르면 런타임에 `ExcelConfigurationException`이 발생합니다.

### 어노테이션 스타일 열거형

- **`StyleColor`**: `NONE`, `WHITE`, `BLACK`, `GRAY`, `LIGHT_GRAY`, `RED`, `GREEN`, `BLUE`, `YELLOW`, `ORANGE`
- **`StyleAlignment`**: `NONE`, `LEFT`, `CENTER`, `RIGHT`
- **`StyleBorder`**: `NONE`, `THIN`, `MEDIUM`, `THICK`

### HEX 색상 지원

`StyleColor`에 없는 색상은 6자리 HEX 문자열(`"#RRGGBB"` 또는 `"RRGGBB"`)로 지정할 수 있습니다.

```kotlin
@Excel
@HeaderStyle(backgroundColorHex = "#4A90D9", fontColorHex = "#FFFFFF")
data class CustomStyled(
    @Column("값", order = 1)
    @BodyStyle(backgroundColorHex = "#F5F5F5")
    val value: String,
)
```

열거형 색상과 HEX 색상을 함께 지정하면 HEX 색상이 우선합니다.

### 어노테이션 스타일 우선순위

어노테이션 방식에서는 하위 단계부터 상위 단계 순으로 `CellStyle.merge`가 누적 적용됩니다.

1. `excelOf(..., theme = ...)`에 전달한 `theme` (최하위)
2. 클래스 레벨 `@HeaderStyle` / `@BodyStyle`
3. 프로퍼티 레벨 `@HeaderStyle` / `@BodyStyle`
4. `@ConditionalStyle` (최상위)

## 시트 기능

### 헤더 그룹

`headerGroup`으로 하위 컬럼 위를 병합하는 2단 헤더를 구성합니다.

```kotlin
excel {
    sheet<Student>("성적표") {
        headerGroup("학생 정보") {
            column("이름") { it.name }
            column("학번") { it.studentId }
        }
        headerGroup("점수") {
            column("수학") { it.math }
            column("영어") { it.english }
        }
        rows(students)
    }
}.writeTo(output)
```

출력 구조:

```text
+-------학생 정보-------+---------점수---------+
+----이름----+----학번----+---수학---+---영어---+
|   김철수   |   20241    |    95    |    88    |
```

`headerGroup` 내부 컬럼은 일반 `column`, 인라인 `style`, `headerStyle`/`bodyStyle` 시그니처를 지원합니다. 병합된 그룹 헤더 셀은 전역 또는 테마 헤더 스타일을 따릅니다.

### 컬럼 너비

기본값인 `ColumnWidth.Auto`는 스트리밍 중 셀 값을 추적해 너비를 계산합니다.
- 한글·한자·일본어 등 CJK 및 전각 문자는 `2.0` 폭, ASCII 문자는 `1.0` 폭으로 계산합니다.
- `2`글자 여백을 더한 뒤 `8`~`100`자 범위로 제한합니다.

고정 너비는 `N.chars`(`io.clroot.excel.chars`)로 지정합니다.

```kotlin
import io.clroot.excel.chars

sheet<User>("사용자") {
    column("이름", width = 20.chars) { it.name }
    column("설명", width = 50.chars) { it.description }
    rows(users)
}
```

### 틀 고정

스크롤 시 상단 행 또는 왼쪽 열을 고정합니다.

```kotlin
sheet<User>("사용자") {
    freezePane(row = 1)           // 헤더 행 고정
    freezePane(row = 1, col = 1)  // 헤더 행과 첫 번째 열 고정
    column("이름") { it.name }
    column("나이") { it.age }
    rows(users)
}
```

`row`와 `col`의 기본값은 `0`이며 음수를 허용하지 않습니다. `headerGroup`을 사용할 때는 `freezePane(row = 2)`로 두 헤더 행을 모두 고정할 수 있습니다.

### 자동 필터

컬럼 헤더 행에 Excel 자동 필터 드롭다운을 추가합니다.

```kotlin
sheet<User>("사용자") {
    autoFilter()
    column("이름") { it.name }
    column("나이") { it.age }
    rows(users)
}
```

`headerGroup`이 있으면 두 번째 행(인덱스 `1`)에, 없으면 첫 번째 행(인덱스 `0`)에 필터가 적용됩니다.

### 줄무늬 행 스타일

짝수 인덱스 데이터 행(`0, 2, 4, ...`)에 배경 등을 적용합니다. `alternateRowStyle`은 해결된 본문 스타일 위에 병합됩니다.

```kotlin
excel {
    styles {
        body {
            bold()
            align(Alignment.CENTER)
        }
    }
    sheet<User>("사용자") {
        alternateRowStyle {
            backgroundColor(Color.LIGHT_GRAY)
        }
        // 짝수 데이터 행 (0, 2, ...): 굵게 + 가운데 정렬 + 밝은 회색 배경
        // 홀수 데이터 행 (1, 3, ...): 굵게 + 가운데 정렬
        column("이름") { it.name }
        rows(users)
    }
}.writeTo(output)
```

### 수식

`io.clroot.excel.core.model.formula`로 수식 셀을 작성합니다. 선행 `=` 기호는 있어도 되고 생략해도 자동으로 정규화됩니다.

```kotlin
import io.clroot.excel.core.model.formula

excel {
    sheet<SummaryRow>("요약") {
        column("항목") { it.label }
        column("합계") { formula("SUM(B2:B100)") }
        column("전체 합계") { formula("=SUM(Sales!B2:B100)") }
        rows(summaryData)
    }
}.writeTo(output)
```

수식 계산과 구문 검사는 파일을 여는 시점에 Excel이 수행하며, `PoiRenderer`가 쓰기 단계에서 수식을 평가하지는 않습니다.

---

DSL·`Sequence`·스타일링·어노테이션·파싱을 검증하는 실행 가능한 예제는 [DocumentationTest.kt](../excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt)에서 확인할 수 있으며 CI의 `:excel-dsl:test`로 검증합니다(JDK 21+ 필요).
