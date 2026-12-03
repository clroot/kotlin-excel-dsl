package io.clroot.excel.examples

import io.clroot.excel.Alignment
import io.clroot.excel.BorderStyle
import io.clroot.excel.CellStyle
import io.clroot.excel.Color
import io.clroot.excel.Column
import io.clroot.excel.Excel
import io.clroot.excel.Theme
import io.clroot.excel.annotation.BodyStyle
import io.clroot.excel.annotation.ConditionalStyle
import io.clroot.excel.annotation.ConditionalStyler
import io.clroot.excel.annotation.HeaderStyle
import io.clroot.excel.annotation.style.StyleAlignment
import io.clroot.excel.annotation.style.StyleColor
import io.clroot.excel.chars
import io.clroot.excel.core.dsl.excel
import io.clroot.excel.core.dsl.fontColor
import io.clroot.excel.core.model.formula
import io.clroot.excel.excelOf
import io.clroot.excel.parser.ExcelParseException
import io.clroot.excel.parser.HeaderMatching
import io.clroot.excel.parser.OnError
import io.clroot.excel.parser.ParseResult
import io.clroot.excel.parser.parseExcel
import io.clroot.excel.render.PoiRenderer
import io.clroot.excel.render.toByteArray
import io.clroot.excel.render.writeTo
import io.kotest.assertions.throwables.shouldThrow
import io.kotest.core.spec.style.StringSpec
import io.kotest.matchers.collections.shouldHaveSize
import io.kotest.matchers.nulls.shouldBeNull
import io.kotest.matchers.shouldBe
import io.kotest.matchers.types.shouldBeInstanceOf
import java.io.ByteArrayOutputStream
import java.math.BigDecimal
import java.time.LocalDate

@Excel
data class User(
    @Column("Name", order = 1) val name: String,
    @Column("Email", order = 2, aliases = ["E-mail", "이메일"]) val email: String,
)

class ScoreStyler : ConditionalStyler<Int> {
    override fun style(value: Int?): CellStyle? =
        when {
            value == null -> null
            value >= 90 -> CellStyle(fontColor = Color.GREEN, bold = true)
            value < 60 -> CellStyle(fontColor = Color.RED)
            else -> null
        }
}

@Excel
@HeaderStyle(bold = true, backgroundColorHex = "#4A90D9", fontColor = StyleColor.WHITE)
@BodyStyle(alignment = StyleAlignment.CENTER)
data class StyledStudent(
    @Column("Name", order = 1)
    @HeaderStyle(backgroundColor = StyleColor.BLUE)
    val name: String,
    @Column("Score", order = 2)
    @ConditionalStyle(ScoreStyler::class)
    val score: Int,
)

@Excel
data class ProductRow(
    @Column("Product", order = 1) val product: String,
    @Column("Amount", order = 2) val amount: Int,
    @Column("Joined", order = 3) val joinedAt: LocalDate,
)

data class Money(val amount: BigDecimal)

@Excel
data class OrderItem(
    @Column("Item", order = 1) val item: String,
    @Column("Price", order = 2) val price: Money,
    @Column("Active", order = 3) val active: Boolean,
)

@Excel
data class StrictRow(
    @Column("Count", order = 1) val count: Int,
    @Column("Enabled", order = 2) val enabled: Boolean,
)

class DocumentationTest : StringSpec({
    val users = listOf(User("Alice", "alice@example.com"), User("Bob", "bob@example.com"))

    "DSL and Sequence example round-trips through the parser" {
        val largeDataSequence = users.asSequence()
        val document =
            excel {
                sheet<User>("Users") {
                    column("Name") { it.name }
                    column("Email") { it.email }
                    rows(largeDataSequence.asIterable())
                }
            }
        val output = ByteArrayOutputStream()
        document.writeTo(output)
        output.toByteArray().inputStream().use { input ->
            parseExcel<User>(input) shouldBe ParseResult.Success(users)
        }
    }

    "annotation example round-trips through the parser" {
        val output = ByteArrayOutputStream()
        excelOf(users).writeTo(output)
        output.toByteArray().inputStream().use { input ->
            parseExcel<User>(input) shouldBe ParseResult.Success(users)
        }
    }

    "DSL rich features render with theme, styles, header groups, formulas, and custom renderer" {
        val items =
            listOf(
                ProductRow("Keyboard", 120000, LocalDate.of(2026, 1, 10)),
                ProductRow("Mouse", -5000, LocalDate.of(2026, 2, 20)),
            )

        val document =
            excel(theme = Theme.Modern) {
                styles {
                    header {
                        bold()
                        align(Alignment.CENTER)
                    }
                    column("Amount") {
                        body {
                            align(Alignment.RIGHT)
                            numberFormat("#,##0")
                        }
                    }
                }
                sheet<ProductRow>("Products") {
                    freezePane(row = 2)
                    autoFilter()
                    alternateRowStyle {
                        backgroundColor(Color.LIGHT_GRAY)
                    }
                    headerGroup("Catalog") {
                        column("Product", width = 20.chars) { it.product }
                        column("Joined", width = 14.chars) { it.joinedAt }
                    }
                    column(
                        "Amount",
                        bodyStyle = {
                            align(Alignment.RIGHT)
                            numberFormat("#,##0")
                            border(BorderStyle.THIN)
                        },
                        conditionalStyle = { value: Int? ->
                            if (value != null && value < 0) fontColor(Color.RED) else null
                        },
                    ) { it.amount }
                    rows(items)
                }
                sheet<Unit>("Summary") {
                    column("Label") { "Total" }
                    column("Value") { formula("SUM(Products!C3:C4)") }
                    rows(listOf(Unit))
                }
            }

        val bytes = document.toByteArray()
        (bytes.isNotEmpty()) shouldBe true

        val customOutput = ByteArrayOutputStream()
        document.writeTo(customOutput, PoiRenderer(rowAccessWindowSize = 50))
        (customOutput.size() > 0) shouldBe true

        customOutput.toByteArray().inputStream().use { input ->
            val parsed =
                parseExcel<ProductRow>(input) {
                    sheetName = "Products"
                    headerRow = 1
                }
            parsed shouldBe ParseResult.Success(items)
        }
    }

    "annotation styling round-trips through the parser" {
        val students = listOf(StyledStudent("Alice", 95), StyledStudent("Bob", 55))
        val output = ByteArrayOutputStream()
        excelOf(students, sheetName = "Students", theme = Theme.Classic).writeTo(output)

        output.toByteArray().inputStream().use { input ->
            val result =
                parseExcel<StyledStudent>(input) {
                    sheetName = "Students"
                }
            result shouldBe ParseResult.Success(students)
        }
    }

    "parsing supports header aliases, validators, custom converters, and strict error reporting" {
        val rawWorkbook =
            excel {
                sheet<List<String>>("Orders") {
                    column("Item") { it[0] }
                    column("Price") { it[1] }
                    column("Active") { it[2] }
                    rows(
                        listOf(
                            listOf("Notebook", "12500.50", "true"),
                            listOf("Pen", "1500.00", "false"),
                        ),
                    )
                }
            }.toByteArray()

        val parsed =
            rawWorkbook.inputStream().use { input ->
                parseExcel<OrderItem>(input) {
                    sheetName = "Orders"
                    headerMatching = HeaderMatching.FLEXIBLE
                    converter<Money> { value -> Money(BigDecimal(value.toString())) }
                    validateRow { require(it.price.amount > BigDecimal.ZERO) { "Price must be positive" } }
                    validateAll { items -> require(items.size == 2) { "Expected 2 items" } }
                }
            }

        val expected =
            listOf(
                OrderItem("Notebook", Money(BigDecimal("12500.50")), true),
                OrderItem("Pen", Money(BigDecimal("1500.00")), false),
            )
        parsed.getOrThrow() shouldBe expected

        val aliasWorkbook =
            excel {
                sheet<User>("Users") {
                    column("Name") { it.name }
                    column("이메일") { it.email }
                    rows(users)
                }
            }.toByteArray()

        aliasWorkbook.inputStream().use { input ->
            parseExcel<User>(input).getOrNull() shouldBe users
        }

        val invalidWorkbook =
            excel {
                sheet<List<String>>("Strict") {
                    column("Count") { it[0] }
                    column("Enabled") { it[1] }
                    rows(listOf(listOf("12.5", "yes")))
                }
            }.toByteArray()

        val failureResult =
            invalidWorkbook.inputStream().use { input ->
                parseExcel<StrictRow>(input) {
                    onError = OnError.COLLECT
                }
            }

        val failure = failureResult.shouldBeInstanceOf<ParseResult.Failure<StrictRow>>()
        failure.errors.shouldHaveSize(2)
        failure.errors[0].rowIndex shouldBe 1
        failure.errors[0].columnHeader shouldBe "Count"
        failure.errors[1].columnHeader shouldBe "Enabled"
        failureResult.getOrNull().shouldBeNull()
        shouldThrow<ExcelParseException> { failureResult.getOrThrow() }
    }
})
