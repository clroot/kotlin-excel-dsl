# kotlin-excel-dsl

[English](README.md)

Apache POI SXSSF 스트리밍을 기반으로 Excel(`.xlsx`) 파일을 타입 안전하게 생성하고 파싱하는 Kotlin DSL·어노테이션 라이브러리입니다.

## 주요 특징

- **DSL & 어노테이션 API**: 단순한 표는 `@Excel` / `@Column`으로 빠르게 만들고, 다중 시트·병합 헤더·세밀한 스타일은 Kotlin DSL로 구성합니다.
- **선언적 스타일링 & 테마**: 전역·컬럼·인라인·줄무늬·값 기반 조건부 스타일을 조합하거나, 기본 테마(`Theme.Modern`, `Theme.Minimal`, `Theme.Classic`)를 바로 적용할 수 있습니다.
- **타입 안전한 파싱**: 유연한 헤더 매칭, 별칭(`aliases`), 행/전체 검증, `ParseResult` 기반 오류 수집을 지원합니다.
- **엄격한 파싱 변환 정책**: `Int`/`Long`과 `Boolean` 변환 시 소수 절사나 임의 문자열 강제 변환 없이 정확한 값만 허용합니다.
- **스트리밍 & 자동 너비 계산**: `Sequence.asIterable()`과 `SXSSFWorkbook` 스트리밍, 스타일 캐싱, CJK(한글/한자) 2배 폭을 반영한 자동 컬럼 너비를 제공합니다.
- **수식 지원**: `formula("SUM(A1:A10)")`로 Excel 수식을 셀에 기록할 수 있습니다.

## 요구사항

- **Kotlin**: 2.2.0+
- **JDK**: 21+

## 설치

Maven Central에서 통합 모듈 `excel-dsl`을 추가하세요 (최신 버전은 [Releases](https://github.com/clroot/kotlin-excel-dsl/releases)에서 확인, 현재 `0.8.0`).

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

필요한 기능만 선택해 개별 모듈(`io.clroot.excel:core`, `annotation`, `render`, `parser`, `theme`)을 의존성으로 추가할 수도 있습니다.

## 빠른 시작

### 1. Kotlin DSL로 생성하기

```kotlin
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.render.writeTo
import java.io.FileOutputStream
import java.time.LocalDate

data class User(val name: String, val age: Int, val joinedAt: LocalDate)

val users = listOf(
    User("김철수", 30, LocalDate.of(2024, 1, 15)),
    User("이영희", 25, LocalDate.of(2024, 3, 20)),
)

val document = excel {
    sheet<User>("사용자") {
        column("이름") { it.name }
        column("나이") { it.age }
        column("가입일") { it.joinedAt }
        rows(users)
    }
}

FileOutputStream("users.xlsx").use { output ->
    document.writeTo(output)
}
```

### 2. 어노테이션으로 생성하기

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.excelOf
import io.clroot.excel.render.writeTo
import java.io.FileOutputStream
import java.time.LocalDate

@Excel
data class User(
    @Column("이름", order = 1) val name: String,
    @Column("나이", order = 2) val age: Int,
    @Column("가입일", order = 3) val joinedAt: LocalDate,
)

FileOutputStream("users.xlsx").use { output ->
    excelOf(users).writeTo(output)
}
```

### 3. Excel 파일 파싱하기

`parseExcel`은 전달받은 `InputStream`을 닫지 않으므로 호출 측에서 `.use`로 닫아야 합니다.

```kotlin
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel
import java.io.FileInputStream

@Excel
data class User(
    @Column("이름") val name: String,
    @Column("이메일", aliases = ["Email"]) val email: String,
)

val result = FileInputStream("users.xlsx").use { input ->
    parseExcel<User>(input)
}

when (result) {
    is ParseResult.Success -> result.data.forEach { println(it) }
    is ParseResult.Failure -> result.errors.forEach { println("${it.rowIndex}: ${it.message}") }
}
```

### 4. 테마, 조건부 스타일, 수식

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
    sheet<Transaction>("거래내역") {
        column("내역") { it.description }
        column("금액", conditionalStyle = { value: Int? ->
            when {
                value == null -> null
                value < 0 -> fontColor(Color.RED)
                value > 1_000_000 -> fontColor(Color.GREEN)
                else -> null
            }
        }) { it.amount }
        rows(transactions)
    }
    sheet<SummaryRow>("요약") {
        column("항목") { it.label }
        column("합계") { formula("SUM(거래내역!B2:B100)") }
        rows(listOf(SummaryRow("총액")))
    }
}.toByteArray()
```

## DSL과 어노테이션 선택 기준

| 기능 | Kotlin DSL (`excel { ... }`) | 어노테이션 (`excelOf(...)`) |
|---|---|---|
| 데이터 클래스 기반 단일 시트 생성 | 지원 | 지원 (최소 코드량) |
| 다중 시트 워크북 | 지원 | 호출당 단일 시트 |
| 병합 헤더 그룹 (`headerGroup`) | 지원 | 미지원 |
| 틀 고정, 자동 필터, 줄무늬 행 | 지원 | 미지원 |
| 인라인/컬럼/전역 스타일 및 숫자 서식 | 지원 | `@HeaderStyle`, `@BodyStyle` (테두리, 색상, 폰트, 정렬) |
| 동적 조건부 스타일 | 컬럼별 람다 | `@ConditionalStyle` + `ConditionalStyler<T>` |
| 왕복 파싱 (`parseExcel`) | 대상 클래스에 `@Excel` / `@Column` 선언 | 동일한 `@Excel` / `@Column` 모델 공유 |

## 문서

- [사용 가이드](docs/guide.ko.md) — DSL 스타일링, 우선순위 규칙, 테마, 어노테이션 스타일링, 헤더 그룹, 수식 및 시트 옵션
- [파싱 가이드](docs/parsing.ko.md) — 파싱 설정 옵션, 헤더 매칭, 지원 타입, 엄격한 변환 정책, 검증
- [에러 처리](docs/error-handling.ko.md) — 예외 계층, 컨텍스트 진단 메시지, `ParseResult` / `ParseError` 처리
- [성능 및 벤치마크](docs/performance.ko.md) — SXSSF 스트리밍 구조, 대용량 데이터 작성 팁, JMH 벤치마크 결과

## 모듈 구조

```text
kotlin-excel-dsl/
├── excel-dsl/   # 핵심 API를 통합 재내보내기하는 모듈 (권장)
├── core/        # 도메인 모델, DSL 빌더, 스타일 정의, 예외 타입
├── annotation/  # @Excel, @Column, @HeaderStyle, @BodyStyle, @ConditionalStyle, excelOf
├── render/      # Apache POI SXSSF 렌더러, 스타일 캐시, CJK 대응 컬럼 너비 계산기
├── theme/       # 기본 테마 (Modern, Minimal, Classic)
├── parser/      # 어노테이션 기반 Excel 파서 및 검증기
└── benchmarks/  # JMH 실행 시간 및 메모리 할당 벤치마크 (배포 제외)
```

## 개발 환경 및 실행 예제

DSL·`Sequence`·스타일링·어노테이션·파싱을 검증하는 [실행 가능한 문서 예제](excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt)는 CI의 `:excel-dsl:test`에서 항상 실행됩니다 (JDK 21+ 필요). 로컬 빌드 방법, JDK 21/25 설정, ABI 검증 및 이슈/PR 규약은 [CONTRIBUTING.md](CONTRIBUTING.md)를 참고하세요.

## 라이선스

[MIT License](LICENSE)
