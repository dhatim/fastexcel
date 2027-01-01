package org.dhatim.fastexcel;

import org.apache.poi.ss.usermodel.DataValidation.ErrorStyle;
import org.apache.poi.ss.usermodel.DataValidationConstraint;
import org.apache.poi.xssf.usermodel.XSSFDataValidation;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.math.BigDecimal;
import java.util.List;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

class DataValidationCompatibilityTest {

    @ParameterizedTest
    @CsvSource({"list, true", "list, false", "listFormula, true", "listFormula, false",
            "custom, true", "custom, false"})
    void errorAlertsWithXmlCharactersRoundTrip(String type, boolean escapeTitle) throws Exception {
        String specialText = "Choose \"A & B\" <or> 'C' — café";
        String title = escapeTitle ? specialText : "Invalid value";
        String message = escapeTitle ? "Choose a valid value" : specialText;
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (Workbook workbook = new Workbook(output, "Test", "1.0")) {
            Worksheet sheet = workbook.newWorksheet("Sheet1");
            sheet.value(0, 1, "A");
            sheet.value(1, 1, "B");
            Range target = sheet.range(0, 0, 1, 0);
            switch (type) {
                case "list":
                    target.validateWithList(sheet.range(0, 1, 1, 1))
                            .errorTitle(title).error(message).showErrorMessage(true);
                    break;
                case "listFormula":
                    target.validateWithListByFormula("$B$1:$B$2")
                            .errorTitle(title).error(message).showErrorMessage(true);
                    break;
                case "custom":
                    target.validateWithFormula("ISNUMBER(A1)")
                            .errorTitle(title).error(message).showErrorMessage(true);
                    break;
                default:
                    throw new IllegalArgumentException(type);
            }
        }

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            assertThat(workbook.getSheetAt(0).getDataValidations()).hasSize(1);
            XSSFDataValidation validation = workbook.getSheetAt(0).getDataValidations().get(0);
            assertThat(validation.getErrorBoxTitle()).isEqualTo(title);
            assertThat(validation.getErrorBoxText()).isEqualTo(message);
            assertThat(validation.getShowErrorBox()).isTrue();
            assertThat(validation.getPromptBoxTitle()).isNull();
            assertThat(validation.getPromptBoxText()).isNull();
            assertThat(validation.getShowPromptBox()).isFalse();
        }
    }

    @ParameterizedTest
    @CsvSource({"list, true", "list, false", "listFormula, true", "listFormula, false",
            "custom, true", "custom, false"})
    void inputPromptsRoundTrip(String type, boolean showInputMessage) throws Exception {
        String title = "Fruit \"A & B\" <choices>";
        String prompt = "Enter a green or red fruit.\nChoose Málaga or 🍐.";
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (Workbook workbook = new Workbook(output, "Test", "1.0")) {
            Worksheet sheet = workbook.newWorksheet("Sheet1");
            sheet.value(0, 1, "Apple");
            sheet.value(1, 1, "Pear");
            Range target = sheet.range(0, 0, 1, 0);
            switch (type) {
                case "list":
                    target.validateWithList(sheet.range(0, 1, 1, 1))
                            .promptTitle(title).prompt(prompt).showInputMessage(showInputMessage)
                            .error("Choose a valid fruit").showErrorMessage(!showInputMessage);
                    break;
                case "listFormula":
                    target.validateWithListByFormula("$B$1:$B$2")
                            .promptTitle(title).prompt(prompt).showInputMessage(showInputMessage)
                            .error("Choose a valid fruit").showErrorMessage(!showInputMessage);
                    break;
                case "custom":
                    target.validateWithFormula("LEN(A1)>0")
                            .promptTitle(title).prompt(prompt).showInputMessage(showInputMessage)
                            .error("Choose a valid fruit").showErrorMessage(!showInputMessage);
                    break;
                default:
                    throw new IllegalArgumentException(type);
            }
        }

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            assertThat(workbook.getSheetAt(0).getDataValidations()).hasSize(1);
            XSSFDataValidation validation = workbook.getSheetAt(0).getDataValidations().get(0);
            assertThat(validation.getPromptBoxTitle()).isEqualTo(title);
            assertThat(validation.getPromptBoxText()).isEqualTo(prompt);
            assertThat(validation.getShowPromptBox()).isEqualTo(showInputMessage);
            assertThat(validation.getErrorBoxText()).isEqualTo("Choose a valid fruit");
            assertThat(validation.getShowErrorBox()).isEqualTo(!showInputMessage);
        }
    }

    @Test
    void numericRangesRoundTripWithTheirTypesAndBounds() throws Exception {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (Workbook workbook = new Workbook(output, "Test", "1.0")) {
            Worksheet sheet = workbook.newWorksheet("Sheet1");
            sheet.range(1, 2, 100, 2).validateWithWholeNumberRange(-2, 99)
                    .allowBlank(false).showErrorMessage(true).errorStyle(DataValidationErrorStyle.STOP);
            sheet.range(1, 3, 100, 3).validateWithDecimalRange(new BigDecimal("-0.25"), new BigDecimal("1.25"));
        }

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            List<XSSFDataValidation> validations = workbook.getSheetAt(0).getDataValidations();
            assertThat(validations).hasSize(2);
            XSSFDataValidation whole = validations.get(0);
            assertThat(whole.getRegions().getCellRangeAddress(0).formatAsString()).isEqualTo("C2:C101");
            assertThat(whole.getEmptyCellAllowed()).isFalse();
            assertThat(whole.getShowErrorBox()).isTrue();
            assertThat(whole.getErrorStyle()).isEqualTo(ErrorStyle.STOP);
            assertThat(whole.getValidationConstraint().getValidationType())
                    .isEqualTo(DataValidationConstraint.ValidationType.INTEGER);
            assertThat(whole.getValidationConstraint().getOperator())
                    .isEqualTo(DataValidationConstraint.OperatorType.BETWEEN);
            assertThat(whole.getValidationConstraint().getFormula1()).isEqualTo("-2");
            assertThat(whole.getValidationConstraint().getFormula2()).isEqualTo("99");

            XSSFDataValidation decimal = validations.get(1);
            assertThat(decimal.getRegions().getCellRangeAddress(0).formatAsString()).isEqualTo("D2:D101");
            assertThat(decimal.getEmptyCellAllowed()).isTrue();
            assertThat(decimal.getValidationConstraint().getValidationType())
                    .isEqualTo(DataValidationConstraint.ValidationType.DECIMAL);
            assertThat(decimal.getValidationConstraint().getOperator())
                    .isEqualTo(DataValidationConstraint.OperatorType.BETWEEN);
            assertThat(decimal.getValidationConstraint().getFormula1()).isEqualTo("-0.25");
            assertThat(decimal.getValidationConstraint().getFormula2()).isEqualTo("1.25");
        }
    }

    @Test
    void reversedNumericBoundsAreNotWritten() throws Exception {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (Workbook workbook = new Workbook(output, "Test", "1.0")) {
            Worksheet sheet = workbook.newWorksheet("Sheet1");
            Range range = sheet.range(0, 0, 1, 0);
            assertThatIllegalArgumentException().isThrownBy(() -> range.validateWithWholeNumberRange(2, 1));
            assertThatIllegalArgumentException().isThrownBy(
                    () -> range.validateWithDecimalRange(new BigDecimal("0.1"), BigDecimal.ZERO));
            range.validateWithWholeNumberRange(1, 1);
        }

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            assertThat(workbook.getSheetAt(0).getDataValidations()).hasSize(1);
        }
    }
}
