# Contributing to kotlin-excel-dsl

Thank you for your interest in contributing to `kotlin-excel-dsl`. This guide covers local setup, contribution conventions, ABI and publication checks, and dependency policies.

## Development Environment

Install **JDK 21** (required for compilation). To verify Java 25 runtime compatibility locally, also install **JDK 25**. The Gradle Wrapper (`9.1.0`) verifies its own SHA-256 checksum and requires no preinstalled system Gradle.

| Purpose | Supported JDK |
|---|---|
| Gradle runtime | 21 or 25 |
| Compilation toolchain | 21 |
| Kotlin JVM target / Java bytecode | 21 |
| Test runtime | 21 (default), or 25 with `-PtestJavaVersion=25` |
| Minimum library runtime | 21 |

Clone the repository and run a full verification build:

```bash
git clone https://github.com/clroot/kotlin-excel-dsl.git
cd kotlin-excel-dsl
export JAVA_HOME=/absolute/path/to/jdk-21
export PATH="$JAVA_HOME/bin:$PATH"
./gradlew --version
./gradlew build --warning-mode=fail
```

To verify tests on JDK 25 while keeping JDK 21 installed for compilation:

```bash
export JAVA_HOME=/absolute/path/to/jdk-25
export PATH="$JAVA_HOME/bin:$PATH"
./gradlew --version
./gradlew build -PtestJavaVersion=25 --warning-mode=fail
```

If your JDKs are outside standard discovery locations, register their absolute paths in `~/.gradle/gradle.properties`:

```properties
org.gradle.java.installations.paths=/absolute/path/to/jdk-21,/absolute/path/to/jdk-25
```

`./gradlew build` runs ktlint checks, unit tests across all modules (test reports are written to `<module>/build/reports/tests/test/index.html`), and Kotlin binary ABI validation.

Validate Maven POM and Gradle Module Metadata generation locally without credentials:

```bash
./gradlew generatePomFileForMavenPublication generateMetadataFileForMavenPublication --warning-mode=fail
```

## Contribution Workflow

Every change belongs to one GitHub issue, and one pull request closes one issue. All code, comments, documentation (except `*.ko.md` Korean translations), commit messages, issues, and pull requests are written in English.

1. **Search or open an issue**: Check open and closed issues first, then use the forms in [`.github/ISSUE_TEMPLATE/`](.github/ISSUE_TEMPLATE/) (`bug_report.yml`, `improvement.yml`, or `new_feature.yml`). Do not report security vulnerabilities as public issues.
2. **Create a feature branch**: Branch from `main` as `feature/GH-<n>-<short-slug>` (for example, `feature/GH-12-upload-size-limit`). Do not commit directly to `main`.
3. **Follow the commit format**: Configure the local commit template once per clone:

   ```bash
   git config commit.template .gitmessage
   ```

   Read [`.gitmessage`](.gitmessage) before committing. Commit subjects use `<KEY>: <Summary>.` (`GH-<n>` for issue work, or a component name such as `core`, `docs`, `build` when there is no issue), capitalized imperative mood, ending with a period. Do not use Conventional Commits prefixes (`feat:`, `fix:`) or trailers such as `Co-Authored-By` or `Signed-off-by`.
4. **Run checks before every commit**:

   ```bash
   ./gradlew build --warning-mode=fail
   ./gradlew generatePomFileForMavenPublication generateMetadataFileForMavenPublication --warning-mode=fail
   ```

5. **Open a pull request**: Use [`.github/pull_request_template.md`](.github/pull_request_template.md). Title the PR `GH-<n>: <Summary>.` and include `Closes #<n>.` on the first line. Pull requests are squash-merged onto `main`.

The `protect main` repository ruleset requires all CI status checks to pass with the branch up to date:

- `build (21)`
- `build (25)`
- `consumer (2.2.0, 21)`
- `consumer (2.3.21, 25)`

## API Compatibility & Verification

### Published Modules and ABI Baselines

The six published modules are `core`, `annotation`, `render`, `parser`, `theme`, and `excel-dsl`. The `benchmarks` module is never published.

Each published module maintains a reviewed JVM ABI baseline in `<module>/api/<module>.api` (`excel-dsl` has an empty baseline because its public surface re-exports the underlying modules). `./gradlew build` and `./gradlew checkKotlinAbi` compare compiled APIs against these baselines:

- Intentional API changes require reviewing source, binary, and behavioral compatibility before running `./gradlew updateKotlinAbi` and committing the `.api` diff.
- Never regenerate an `.api` baseline merely to make CI pass.
- Breaking changes require an explicit migration plan and version decision.

### Standalone Consumer Compatibility Tests

CI compiles and runs the executable documentation round-trip examples in the standalone `compatibility` project using **Kotlin 2.2.0 / JDK 21** and **Kotlin 2.3.21 / JDK 25**. It resolves only published artifacts from a temporary local repository without project dependencies or source sharing.

Whenever you update examples in [`excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt`](excel-dsl/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt), keep [`compatibility/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt`](compatibility/src/test/kotlin/io/clroot/excel/examples/DocumentationTest.kt) identical.

To reproduce the full publication and consumer verification locally (requires JDK 21 and JDK 25):

```bash
rm -rf build/verification-repository
./gradlew build publishAllPublicationsToVerificationRepository -Pversion=0.0.0-verification
python3 scripts/verify-publication.py build/verification-repository 0.0.0-verification
./gradlew -p compatibility test -PconsumerKotlin=2.2.0 -PconsumerJava=21 \
  -PartifactVersion=0.0.0-verification -PartifactRepository="$PWD/build/verification-repository"
./gradlew -p compatibility clean test -PconsumerKotlin=2.3.21 -PconsumerJava=25 \
  -PartifactVersion=0.0.0-verification -PartifactRepository="$PWD/build/verification-repository"
```

## Releases

Before releasing:

1. Ensure CI is green on the target commit, review any `.api` changes, and run the local publication verification steps above.
2. Publish a GitHub release tagged `vX.Y.Z` (or `X.Y.Z`), or trigger [`.github/workflows/publish.yml`](.github/workflows/publish.yml) manually via `workflow_dispatch` with an explicit `X.Y.Z` version.

Only stable numeric versions are accepted by `scripts/release-version.py`; snapshots and malformed tags fail before building or publishing. The release workflow signs and publishes the six modules to Maven Central and generates SLSA provenance attestations for all six JARs.

## Dependency & Toolchain Policy

- Shared dependency and plugin versions live in [`gradle/libs.versions.toml`](gradle/libs.versions.toml).
- **Kotlin compiler floor**: The library builds with Kotlin `2.3.21` while verifying compatibility with Kotlin `2.2.0` consumers in CI. Kotlin compiler upgrades are compatibility decisions that can affect metadata and transitive stdlib/reflect constraints; they are excluded from grouped Dependabot updates and must preserve consumer verification.
- **Formatting**: The `ktlint` Gradle plugin (`14.2.0`) runs with the `ktlint` engine pinned to `1.0.1` in `gradle/libs.versions.toml` to keep formatting rules stable across builds.
- **Dependabot**: Checks Gradle dependencies and GitHub Actions weekly (`.github/dependabot.yml`), grouping minor and patch updates while keeping major updates separate.
- **Runtime dependency inspection**: To inspect the resolved Apache POI runtime dependency graph, run:

  ```bash
  ./gradlew :render:dependencies --configuration runtimeClasspath
  ```
