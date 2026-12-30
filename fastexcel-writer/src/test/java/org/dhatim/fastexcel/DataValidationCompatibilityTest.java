package org.dhatim.fastexcel;

import org.apache.poi.ss.usermodel.DataValidation.ErrorStyle;
import org.apache.poi.xssf.usermodel.XSSFDataValidation;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.parallel.ResourceLock;
import org.junit.jupiter.api.parallel.Resources;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.Locale;

import static org.assertj.core.api.Assertions.assertThat;

class DataValidationCompatibilityTest {

    @Test
    @ResourceLock(Resources.LOCALE)
    void errorStylesRoundTripWithTurkishDefaultLocale() throws Exception {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        Locale original = Locale.getDefault();
        Locale display = Locale.getDefault(Locale.Category.DISPLAY);
        Locale format = Locale.getDefault(Locale.Category.FORMAT);
        try {
            Locale.setDefault(Locale.forLanguageTag("tr-TR"));
            try (Workbook workbook = new Workbook(output, "Test", "1.0")) {
                Worksheet sheet = workbook.newWorksheet("Sheet1");
                sheet.range(0, 0, 1, 0).validateWithFormula("ISNUMBER(A1)");
                sheet.range(0, 1, 1, 1).validateWithFormula("ISNUMBER(B1)")
                        .errorStyle(DataValidationErrorStyle.WARNING);
            }
        } finally {
            Locale.setDefault(original);
            Locale.setDefault(Locale.Category.DISPLAY, display);
            Locale.setDefault(Locale.Category.FORMAT, format);
        }

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()))) {
            assertThat(workbook.getSheetAt(0).getDataValidations())
                    .extracting(XSSFDataValidation::getErrorStyle)
                    .containsExactlyInAnyOrder(ErrorStyle.INFO, ErrorStyle.WARNING);
        }
    }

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
}
