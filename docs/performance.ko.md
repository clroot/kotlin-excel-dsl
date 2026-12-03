# 성능 및 벤치마크

[English](performance.md)

`kotlin-excel-dsl`은 Apache POI `SXSSFWorkbook` 기반 스트리밍으로 수십만~백만 행 규모의 `.xlsx` 파일도 제한된 메모리로 생성합니다.

## 목차

- [스트리밍 아키텍처](#스트리밍-아키텍처)
- [대용량 데이터 모범 사례](#대용량-데이터-모범-사례)
- [JMH 벤치마크](#jmh-벤치마크)
  - [벤치마크 실행](#벤치마크-실행)
  - [측정 방법](#측정-방법)
  - [로컬 기준 측정 결과](#로컬-기준-측정-결과)

## 스트리밍 아키텍처

- **윈도우 기반 행 플러시 (`SXSSFWorkbook`)**: `PoiRenderer`는 기본 `rowAccessWindowSize = 100`을 사용하여 최근 100행만 메모리에 유지하고 이전 행은 임시 XML 스토리지로 플러시합니다.
- **스타일·폰트 캐싱 (`StyleCache`)**: 동일한 `CellStyle`과 폰트 조합을 워크북 단위로 재사용하여 Excel/POI의 약 64,000개 셀 스타일 상한에 도달하지 않도록 합니다.
- **증분 컬럼 너비 추적 (`ColumnWidthTracker`)**: `ColumnWidth.Auto` 컬럼은 전체 행을 메모리에 쌓지 않고 셀이 스트리밍될 때마다 최대 너비를 점진적으로 갱신합니다.

## 대용량 데이터 모범 사례

1. **`Sequence.asIterable()`로 지연 스트리밍**: `rows(...)`는 `Iterable<T>`를 받으므로 `sequence.asIterable()`을 전달하면 전체 `List`를 힙에 올리지 않습니다.

   ```kotlin
   val dataSequence: Sequence<User> = fetchUsersLazily()

   excel {
       sheet<User>("사용자") {
           column("이름") { it.name }
           column("이메일") { it.email }
           rows(dataSequence.asIterable())
       }
   }.writeTo(output)
   ```

2. **`OutputStream`으로 직접 출력**: 대용량 내보내기에서는 압축된 `.xlsx` 바이트 전체를 힙에 올리는 `toByteArray()` 대신 `writeTo(fileOrResponseStream)`을 사용하세요.
3. **불필요한 자동 너비 계산 생략**: 수백만 셀을 출력할 때 `width = 20.chars`처럼 고정 너비를 지정하면 셀별 문자열 폭 계산을 건너뛸 수 있습니다.
4. **조건부 스타일 조합 수 제한**: `StyleCache` 효율을 유지하려면 행마다 새로운 스타일을 생성하기보다 제한된 수의 스타일(예: 상태별 색상)을 반환하세요.
5. **`PoiRenderer(rowAccessWindowSize)` 조정**: 힙 여유가 있다면 윈도우를 키워 임시 파일 플러시 빈도를 줄이고, 힙 제한이 엄격하다면 윈도우를 낮출 수 있습니다.

## JMH 벤치마크

### 벤치마크 실행

실행 시간 측정과 GC 할당 프로파일링은 분리해 실행합니다.

```bash
./gradlew :benchmarks:jmh --rerun-tasks
./gradlew :benchmarks:jmh -PallocationProfile --rerun-tasks
```

### 측정 방법

- **환경**: JMH `1.37`, fork 1개, 스레드 1개, warmup 2회 × 1초, 측정 3회 × 1초 (대용량 행 작업 1회는 1초를 넘을 수 있음).
- **워크로드**: 4개 컬럼(`Long`, `String`, `Double`, `LocalDate`), 10만 / 50만 / 100만 행 지연 생성, DSL 구성, null 출력 스트림으로의 SXSSF `.xlsx` 렌더링(디스크 최종 저장 제외, SXSSF 임시 파일 I/O 포함).
- **할당량 해석**: GC 프로파일러 수치는 작업당 **누적 할당 바이트**이며 피크 힙이나 잔존 메모리가 아닙니다.
- **범위**: 짧은 로컬 기준 측정이므로 환경 간 성능 보장이나 CI 합격 기준으로 사용하지 않습니다. 정밀 비교에는 고정 힙 설정에서 더 긴 warmup과 다중 fork를 사용하세요.

### 로컬 기준 측정 결과

측정일: **2026-11-02** (Intel Core Ultra 7 270K Plus, WSL2 x86_64, Temurin `21.0.13+9`, Kotlin `2.3.21`, Gradle `9.1.0`). 원본 JSON 및 JVM 인자 전체는 [benchmarks/results/README.md](../benchmarks/results/README.md)에 기록되어 있습니다.

| 행 수 | POI 6.0.0 (`ms/op`) | POI 6.0.0 누적 할당 (`B/op`) | POI 5.5.1 참고 (`ms/op`) |
|---|---:|---:|---:|
| 10만 행 (100K) | 359.80 | 291,105,618 | 330.46 |
| 50만 행 (500K) | 1,716.10 | 1,450,056,576 | 1,683.16 |
| 100만 행 (1M) | 3,393.91 | 2,925,406,723 | 3,268.07 |

---

DSL·`Sequence`·어노테이션·파싱을 검증하는 실행 가능한 예제는 [DocumentationTest.kt](../excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt)에서 확인할 수 있으며 CI의 `:excel-dsl:test`로 검증합니다(JDK 21+ 필요).
