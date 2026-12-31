package org.dhatim.fastexcel;

import org.apache.poi.ss.formula.WorkbookEvaluator;
import org.apache.poi.ss.usermodel.DataValidation.ErrorStyle;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.*;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTAutoFilter;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.ZonedDateTime;
import java.time.format.DateTimeFormatter;
import java.time.temporal.ChronoUnit;
import java.util.Date;
import java.util.concurrent.CompletableFuture;
import java.util.concurrent.ExecutionException;
import java.util.stream.Collectors;
import java.util.stream.IntStream;

import static org.apache.poi.ss.usermodel.BorderStyle.*;
import static org.assertj.core.api.Assertions.assertThat;
import static org.dhatim.fastexcel.CorrectnessTest.writeWorkbook;
import static org.dhatim.fastexcel.SheetProtectionOption.*;
import static org.junit.jupiter.api.Assertions.*;

class PoiCompatibilityTest {

    @ParameterizedTest
    @ValueSource(strings = {"IF(A1<2,\"less\",\"more\")", "A1&\" & \"&A2", "LEN(\"&lt;\")"})
    void cellFormulaPreservesExpression(String formula) throws IOException {
        byte[] data = writeWorkbook(wb -> wb.newWorksheet("Formula").formula(0, 0, formula));

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            assertThat(workbook.getSheetAt(0).getRow(0).getCell(0).getCellFormula()).isEqualTo(formula);
        }
    }

    @Test
    void singleWorksheet() throws Exception {
        String sheetName = "Worksheet 1";
        String stringValue = "Sample text with chars to escape : < > & \\ \" ' ~ é è à ç ù µ £ €";
        Date dateValue = new Date();
        // We truncate to milliseconds because JDK 9 gives microseconds, whereas Excel format supports only milliseconds
        LocalDateTime localDateTimeValue = LocalDateTime.now().truncatedTo(ChronoUnit.MILLIS);
        ZoneId timezone = ZoneId.of("Australia/Sydney");
        ZonedDateTime zonedDateValue = ZonedDateTime.ofInstant(dateValue.toInstant().truncatedTo(ChronoUnit.MILLIS), timezone);
        double doubleValue = 1.234;
        int intValue = 2_016;
        long longValue = 2_016_000_000_000L;
        BigDecimal bigDecimalValue = BigDecimal.TEN;
        HyperLink hyperlinkValue = new HyperLink("https://github.com/dhatim/fastexcel?a=1&b=2");
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet(sheetName);
            ws.paperSize(PaperSize.A4_PAPER);
            ws.pageOrientation("landscape");
            ws.pageScale(80);
            ws.width(0, 2);
            int i = 1;
            ws.hideRow(i);
            ws.value(i, i++, stringValue);
            ws.inlineString(i, i++, stringValue);
            ws.value(i, i++, dateValue);
            ws.value(i, i++, localDateTimeValue);
            ws.value(i, i++, zonedDateValue);
            ws.value(i, i++, doubleValue);
            ws.value(i, i++, intValue);
            ws.value(i, i++, longValue);
            ws.value(i, i++, bigDecimalValue);
            ws.value(i, i++, Boolean.TRUE);
            ws.value(i, i++, Boolean.FALSE);
            ws.hyperlink(i,i++, hyperlinkValue);
            try {
                ws.close();
            } catch (IOException ex) {
                throw new RuntimeException(ex);
            }
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getActiveSheetIndex()).isEqualTo(0);
        assertThat(xwb.getNumberOfSheets()).isEqualTo(1);
        XSSFSheet xws = xwb.getSheet(sheetName);
        assertThat(xws.getRowSumsBelow()).isEqualTo(true);
        assertThat(xws.getRowSumsRight()).isEqualTo(true);
        assertThat(xws.getPrintSetup().getPaperSizeEnum()).isEqualTo(org.apache.poi.ss.usermodel.PaperSize.A4_PAPER);
        assertThat(xws.getPrintSetup().getOrientation()).isEqualTo(PrintOrientation.LANDSCAPE);
        assertThat(xws.getPrintSetup().getScale()).isEqualTo((short)80);
        Comparable<XSSFRow> row = xws.getRow(0);
        assertThat(row).isNull();
        int i = 1;
        // poi column width is in 1/256 characters
        assertThat(xws.getColumnWidth(0) / 256).isEqualTo(2);
        assertThat(xws.getRow(i).getZeroHeight()).isTrue();
        assertThat(xws.getRow(i).getCell(i++).getStringCellValue()).isEqualTo(stringValue);
        assertThat(xws.getRow(i).getCell(i++).getStringCellValue()).isEqualTo(stringValue);
        assertThat(xws.getRow(i).getCell(i++).getDateCellValue()).isEqualTo(dateValue);
        // Check zoned timestamps have the same textual representation as the Dates extracted from the workbook
        // (Excel date serial numbers do not carry timezone information)
        assertThat(DateTimeFormatter.ISO_LOCAL_DATE_TIME.format(xws.getRow(i).getCell(i++).getLocalDateTimeCellValue()))
                .isEqualTo(DateTimeFormatter.ISO_LOCAL_DATE_TIME.format(localDateTimeValue));
        assertThat(DateTimeFormatter.ISO_LOCAL_DATE_TIME.format(ZonedDateTime.of(xws.getRow(i).getCell(i++).getLocalDateTimeCellValue(), timezone)))
                .isEqualTo(DateTimeFormatter.ISO_LOCAL_DATE_TIME.format(zonedDateValue));
        assertThat(xws.getRow(i).getCell(i++).getNumericCellValue()).isEqualTo(doubleValue);
        assertThat(xws.getRow(i).getCell(i++).getNumericCellValue()).isEqualTo(intValue);
        assertThat(xws.getRow(i).getCell(i++).getNumericCellValue()).isEqualTo(longValue);
        assertThat(new BigDecimal(xws.getRow(i).getCell(i++).getRawValue())).isEqualTo(bigDecimalValue);
        assertThat(xws.getRow(i).getCell(i++).getBooleanCellValue()).isTrue();
        assertThat(xws.getRow(i).getCell(i++).getBooleanCellValue()).isFalse();
        assertThat(xws.getRow(i).getCell(i++).getHyperlink().getAddress()).isEqualTo(hyperlinkValue.getLinkStr());
    }


    @Test
    void equalHyperlinksInSeveralCells() throws Exception {
        String link = "https://github.com/dhatim/fastexcel";
        HyperLink reused = HyperLink.internal("Sheet1!A1", "top");
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.hyperlink(0, 0, new HyperLink(link, "fastexcel"));
            ws.hyperlink(1, 0, new HyperLink(link, "fastexcel"));
            ws.hyperlink(2, 0, reused);
            ws.range(3, 0, 3, 1).setHyperlink(reused);
        });

        try (XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            XSSFSheet xws = xwb.getSheetAt(0);
            assertThat(xws.getHyperlinkList()).extracting(XSSFHyperlink::getCellRef)
                    .containsExactly("A1", "A2", "A3", "A4:B4");
            assertThat(xws.getHyperlink(0, 0).getAddress()).isEqualTo(link);
            assertThat(xws.getHyperlink(1, 0).getAddress()).isEqualTo(link);
            assertThat(xws.getHyperlink(2, 0).getLocation()).isEqualTo("Sheet1!A1");
            assertThat(xws.getHyperlink(3, 0).getLocation()).isEqualTo("Sheet1!A1");
        }
    }

    @Test
    void hyperlinkSetAgainOnACellReplacesTheFirst() throws Exception {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.hyperlink(0, 0, new HyperLink("https://github.com/dhatim", "dhatim"));
            ws.hyperlink(0, 0, new HyperLink("https://github.com/dhatim/fastexcel", "fastexcel"));
        });

        try (XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            XSSFSheet xws = xwb.getSheetAt(0);
            assertThat(xws.getRow(0).getCell(0).getStringCellValue()).isEqualTo("fastexcel");
            assertThat(xws.getHyperlinkList()).extracting(XSSFHyperlink::getAddress)
                    .containsExactly("https://github.com/dhatim/fastexcel");
        }
    }

    @Test
    void multipleWorksheets() throws Exception {
        int numWs = 10;
        int numRows = 5000;
        int numCols = 6;
        byte[] data = writeWorkbook(wb -> {
            @SuppressWarnings("unchecked")
            CompletableFuture<Void>[] cfs = new CompletableFuture[numWs];
            for (int i = 0; i < cfs.length; ++i) {
                Worksheet ws = wb.newWorksheet("Sheet " + i);
                ws.rowSumsRight(i == 0);
                ws.rowSumsBelow(i == 0);
                CompletableFuture<Void> cf = CompletableFuture.runAsync(() -> {
                    for (int j = 0; j < numCols; ++j) {
                        ws.value(0, j, "Column " + j);
                        ws.style(0, j).bold().fontSize(12).fillColor(Color.GRAY2).set();
                        for (int k = 1; k <= numRows; ++k) {
                            switch (j) {
                                case 0:
                                    ws.value(k, j, "String value " + k);
                                    break;
                                case 1:
                                    ws.value(k, j, 2);
                                    break;
                                case 2:
                                    ws.value(k, j, 3L);
                                    break;
                                case 3:
                                    ws.value(k, j, 0.123);
                                    break;
                                case 4:
                                    ws.value(k, j, new Date());
                                    ws.style(k, j).format("yyyy-MM-dd HH:mm:ss").set();
                                    break;
                                case 5:
                                    ws.value(k, j, LocalDate.now());
                                    ws.style(k, j).format("yyyy-MM-dd").set();
                                    break;
                                default:
                                    throw new IllegalArgumentException();
                            }
                        }
                    }
                    ws.formula(numRows + 1, 1, "SUM(" + ws.range(1, 1, numRows, 1).toString() + ")");
                    ws.formula(numRows + 1, 2, "SUM(" + ws.range(1, 2, numRows, 2).toString() + ")");
                    ws.formula(numRows + 1, 3, "SUM(" + ws.range(1, 3, numRows, 3).toString() + ")");
                    ws.formula(numRows + 1, 4, "AVERAGE(" + ws.range(1, 4, numRows, 4).toString() + ")");
                    ws.style(numRows + 1, 4).format("yyyy-MM-dd HH:mm:ss").set();
                    ws.formula(numRows + 1, 5, "AVERAGE(" + ws.range(1, 5, numRows, 5).toString() + ")");
                    ws.style(numRows + 1, 5).format("yyyy-MM-dd").bold().italic().fontColor(Color.RED).fontName("Garamond").fontSize(new BigDecimal("14.5")).horizontalAlignment("center").verticalAlignment("top").wrapText(true).set();
                    ws.range(1, 0, numRows, numCols - 1).style().borderColor(Color.RED).borderStyle(BorderStyle.THICK).shadeAlternateRows(Color.RED).set();
                });
                cfs[i] = cf;
            }
            try {
                CompletableFuture.allOf(cfs).get();
            } catch (InterruptedException | ExecutionException ex) {
                throw new RuntimeException(ex);
            }
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getActiveSheetIndex()).isEqualTo(0);
        assertThat(xwb.getNumberOfSheets()).isEqualTo(numWs);
        for (int i = 0; i < numWs; ++i) {
            assertThat(xwb.getSheetName(i)).isEqualTo("Sheet " + i);
            XSSFSheet xws = xwb.getSheetAt(i);
            assertThat(xws.getRowSumsRight()).isEqualTo(i == 0);
            assertThat(xws.getRowSumsBelow()).isEqualTo(i == 0);
            assertThat(xws.getLastRowNum()).isEqualTo(numRows + 1);
            for (int j = 1; j <= numRows; ++j) {
                assertThat(xws.getRow(j).getCell(0).getStringCellValue()).isEqualTo("String value " + j);
            }
            assertThat(xws.getRow(numRows+1).getCell(1).getCellFormula()).isEqualTo("SUM(B2:B5001)");
            assertThat(xws.getRow(numRows+1).getCell(2).getCellFormula()).isEqualTo("SUM(C2:C5001)");
            assertThat(xws.getRow(numRows+1).getCell(3).getCellFormula()).isEqualTo("SUM(D2:D5001)");
            assertThat(xws.getRow(numRows+1).getCell(4).getCellFormula()).isEqualTo("AVERAGE(E2:E5001)");
            assertThat(xws.getRow(numRows+1).getCell(5).getCellFormula()).isEqualTo("AVERAGE(F2:F5001)");
        }
    }


    @Test
    void sortWorksheets() throws Exception {
        int numWs = 3;
        byte[] data = writeWorkbook(wb -> {
            for (int i = 0; i < numWs; ++i) {
                wb.newWorksheet("Sheet " + i);
            }
            // sort sheet in reverse order
            wb.sortWorksheets((s1, s2) -> -(s1.getName().compareTo(s2.getName())));
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getActiveSheetIndex()).isEqualTo(0);
        assertThat(xwb.getNumberOfSheets()).isEqualTo(numWs);
        assertThat(IntStream.range(0, numWs).mapToObj(xwb::getSheetName))
                .containsExactly("Sheet 2", "Sheet 1", "Sheet 0");
    }

    @Test
    void font() throws Exception {
        String sheetName = "Worksheet 1";
        String bold = "Bold";
        String italic = "Italic";
        String underlined = "Underlined";
        String strikethrough = "Strikethrough";
        String bold_italic = "Bold_italic";
        String bold_underlined = "Bold_underlined";
        String bold_strikethrough = "Bold_strikethrough";
        String italic_underlinded = "Italic_underlined";
        String italic_strikethrough = "Italic_strikethrough";
        String underlined_strikethrough = "Underlined_strikethrough";
        String all_four = "All_four";
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet(sheetName);
            ws.value(0, 0, bold);
            ws.style(0, 0).bold().set();
            ws.value(0, 1, italic);
            ws.style(0, 1).italic().set();
            ws.value(0, 2, underlined);
            ws.style(0, 2).underlined().set();
            ws.value(0, 3, strikethrough);
            ws.style(0, 3).strikethrough().set();
            ws.value(0, 4, bold_italic);
            ws.style(0, 4).bold().italic().set();
            ws.value(0, 5, bold_underlined);
            ws.style(0, 5).bold().underlined().set();
            ws.value(0, 6, bold_strikethrough);
            ws.style(0, 6).bold().strikethrough().set();
            ws.value(0, 7, italic_underlinded);
            ws.style(0, 7).italic().underlined().set();
            ws.value(0, 8, italic_strikethrough);
            ws.style(0, 8).italic().strikethrough().set();
            ws.value(0, 9, underlined_strikethrough);
            ws.style(0, 9).underlined().strikethrough().set();
            ws.value(0, 10, all_four);
            ws.style(0, 10).bold().italic().underlined().strikethrough().set();
            try {
                ws.close();
            } catch (IOException ex) {
                throw new RuntimeException(ex);
            }
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheet(sheetName);
        assertTrue(xws.getRow(0).getCell(0).getCellStyle().getFont().getBold());
        assertTrue(xws.getRow(0).getCell(1).getCellStyle().getFont().getItalic());
        assertEquals(FontUnderline.valueOf(xws.getRow(0).getCell(2).getCellStyle().getFont().getUnderline()), FontUnderline.SINGLE);
        assertTrue(xws.getRow(0).getCell(3).getCellStyle().getFont().getStrikeout());

        assertTrue(xws.getRow(0).getCell(4).getCellStyle().getFont().getBold());
        assertTrue(xws.getRow(0).getCell(4).getCellStyle().getFont().getItalic());
        assertTrue(xws.getRow(0).getCell(5).getCellStyle().getFont().getBold());
        assertEquals(FontUnderline.valueOf(xws.getRow(0).getCell(5).getCellStyle().getFont().getUnderline()), FontUnderline.SINGLE);
        assertTrue(xws.getRow(0).getCell(6).getCellStyle().getFont().getBold());
        assertTrue(xws.getRow(0).getCell(6).getCellStyle().getFont().getStrikeout());
        assertTrue(xws.getRow(0).getCell(7).getCellStyle().getFont().getItalic());
        assertEquals(FontUnderline.valueOf(xws.getRow(0).getCell(7).getCellStyle().getFont().getUnderline()), FontUnderline.SINGLE);
        assertTrue(xws.getRow(0).getCell(8).getCellStyle().getFont().getItalic());
        assertTrue(xws.getRow(0).getCell(8).getCellStyle().getFont().getStrikeout());
        assertEquals(FontUnderline.valueOf(xws.getRow(0).getCell(9).getCellStyle().getFont().getUnderline()), FontUnderline.SINGLE);
        assertTrue(xws.getRow(0).getCell(9).getCellStyle().getFont().getStrikeout());

        assertTrue(xws.getRow(0).getCell(10).getCellStyle().getFont().getBold());
        assertTrue(xws.getRow(0).getCell(10).getCellStyle().getFont().getItalic());
        assertEquals(FontUnderline.valueOf(xws.getRow(0).getCell(10).getCellStyle().getFont().getUnderline()), FontUnderline.SINGLE);
        assertTrue(xws.getRow(0).getCell(10).getCellStyle().getFont().getStrikeout());

    }

    @Test
    void borders() throws Exception {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.style(1, 1).borderStyle(BorderStyle.THIN).set();
            ws.style(1, 2).borderStyle(BorderStyle.THICK).borderColor(Color.RED).set();
            ws.style(1, 3).borderStyle(BorderSide.BOTTOM, BorderStyle.THICK).borderColor(BorderSide.BOTTOM, Color.RED).set();
            ws.style(1, 4).borderStyle(BorderSide.TOP, BorderStyle.THIN).set();
            ws.style(1, 5).borderStyle(BorderSide.LEFT, BorderStyle.THIN).borderStyle(BorderSide.BOTTOM, BorderStyle.THICK).set();
            ws.style(1, 6).borderStyle(BorderSide.RIGHT, BorderStyle.THIN).set();
            for (int col = 1; col < 10; ++col) {
                ws.style(2, col).borderStyle(BorderSide.LEFT, BorderStyle.THIN).borderStyle(BorderSide.BOTTOM, BorderStyle.THIN).set();
            }
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getActiveSheetIndex()).isEqualTo(0);
        assertThat(xwb.getNumberOfSheets()).isEqualTo(1);
        XSSFSheet xws = xwb.getSheetAt(0);
        assertThat(xws.getLastRowNum()).isEqualTo(2);

        assertThat(xws.getRow(1).getCell(1).getCellStyle().getTopBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getLeftBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getBottomBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getRightBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getBorderTop()).isEqualTo(THIN);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getBorderLeft()).isEqualTo(THIN);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getBorderBottom()).isEqualTo(THIN);
        assertThat(xws.getRow(1).getCell(1).getCellStyle().getBorderRight()).isEqualTo(THIN);

        byte[] red = new byte[3];
        red[0] = -1;
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getTopBorderXSSFColor().getRGB()).isEqualTo(red);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getLeftBorderXSSFColor().getRGB()).isEqualTo(red);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getBottomBorderXSSFColor().getRGB()).isEqualTo(red);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getRightBorderXSSFColor().getRGB()).isEqualTo(red);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getBorderTop()).isEqualTo(THICK);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getBorderLeft()).isEqualTo(THICK);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getBorderBottom()).isEqualTo(THICK);
        assertThat(xws.getRow(1).getCell(2).getCellStyle().getBorderRight()).isEqualTo(THICK);

        assertThat(xws.getRow(1).getCell(3).getCellStyle().getTopBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getLeftBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getBottomBorderXSSFColor().getRGB()).isEqualTo(red);
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getRightBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getBorderTop()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getBorderLeft()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getBorderBottom()).isEqualTo(org.apache.poi.ss.usermodel.BorderStyle.THICK);
        assertThat(xws.getRow(1).getCell(3).getCellStyle().getBorderRight()).isEqualTo(NONE);

        assertThat(xws.getRow(1).getCell(4).getCellStyle().getTopBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getLeftBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getBottomBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getRightBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getBorderTop()).isEqualTo(org.apache.poi.ss.usermodel.BorderStyle.THIN);
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getBorderLeft()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getBorderBottom()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(4).getCellStyle().getBorderRight()).isEqualTo(NONE);

        assertThat(xws.getRow(1).getCell(5).getCellStyle().getTopBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getLeftBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getBottomBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getRightBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getBorderTop()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getBorderLeft()).isEqualTo(THIN);
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getBorderBottom()).isEqualTo(THICK);
        assertThat(xws.getRow(1).getCell(5).getCellStyle().getBorderRight()).isEqualTo(NONE);

        assertThat(xws.getRow(1).getCell(6).getCellStyle().getTopBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getLeftBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getBottomBorderXSSFColor()).isNull();
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getRightBorderColor()).isEqualTo(IndexedColors.BLACK.index);
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getBorderTop()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getBorderLeft()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getBorderBottom()).isEqualTo(NONE);
        assertThat(xws.getRow(1).getCell(6).getCellStyle().getBorderRight()).isEqualTo(THIN);

        for (int col = 1; col < 10; ++col) {
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getTopBorderXSSFColor()).isNull();
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getLeftBorderColor()).isEqualTo(IndexedColors.BLACK.index);
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getBottomBorderColor()).isEqualTo(IndexedColors.BLACK.index);
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getRightBorderXSSFColor()).isNull();
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getBorderTop()).isEqualTo(NONE);
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getBorderLeft()).isEqualTo(THIN);
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getBorderBottom()).isEqualTo(THIN);
            assertThat(xws.getRow(2).getCell(col).getCellStyle().getBorderRight()).isEqualTo(NONE);
        }
    }

    @Test
    void listValidations() throws Exception {

        String errMsg = "Error Message";
        String errTitle = "Error Title";

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");

            Worksheet listWs = wb.newWorksheet("Lists");
            listWs.value(0, 0, "val1");
            listWs.value(1, 0, "val2");

            Range listRange = listWs.range(0, 0, 1, 0);

            ListDataValidation listDataValidation = ws.range(0, 0, 100, 0).validateWithList(listRange);
            listDataValidation
                    .allowBlank(false)
                    .error(errMsg)
                    .errorTitle(errTitle)
                    .errorStyle(DataValidationErrorStyle.WARNING)
                    .showErrorMessage(true);
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getNumberOfSheets()).isEqualTo(2);
        XSSFSheet xws = xwb.getSheetAt(0);

        assertThat(xws.getDataValidations().size()).isEqualTo(1);

        XSSFDataValidation dataValidation = xws.getDataValidations().get(0);

        assertThat(dataValidation.getEmptyCellAllowed()).isFalse();
        assertThat(dataValidation.getErrorBoxText()).isEqualTo(errMsg);
        assertThat(dataValidation.getErrorBoxTitle()).isEqualTo(errTitle);
        assertThat(dataValidation.getErrorStyle()).isEqualTo(ErrorStyle.WARNING);
        assertThat(dataValidation.getShowErrorBox()).isTrue();
        assertThat(dataValidation.getSuppressDropDownArrow()).isTrue();
        assertThat(dataValidation.getRegions().getCellRangeAddresses().length).isEqualTo(1);

        CellRangeAddress cellRangeAddress = dataValidation.getRegions().getCellRangeAddress(0);
        assertThat(cellRangeAddress.getFirstColumn()).isEqualTo(0);
        assertThat(cellRangeAddress.getLastColumn()).isEqualTo(0);
        assertThat(cellRangeAddress.getFirstRow()).isEqualTo(0);
        assertThat(cellRangeAddress.getLastRow()).isEqualTo(100);

        DataValidationConstraint validationConstraint = dataValidation.getValidationConstraint();
        assertThat(validationConstraint.getFormula1().toLowerCase()).isEqualToIgnoringCase("'Lists'!$A$1:$A$2");
    }

    @Test
    void listFormulaValidations() throws Exception {

        String errMsg = "Error Message";
        String errTitle = "Error Title";

        String mainWorksheet = "Worksheet 1";
        String worksheetWithListValues = "Lists";

        // name of named range to add
        String namedRange = "VALUES";

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet(mainWorksheet);

            // add list of values
            Worksheet listWs = wb.newWorksheet(worksheetWithListValues);
            listWs.value(0, 0, "val1");
            listWs.value(1, 0, "val2");

            // hidden worksheet with values
            listWs.setVisibilityState(VisibilityState.HIDDEN);

            Range listRange = listWs.range(0, 0, 1, 0);
            // the folder scope to the range allows to show the "named range" if the list worksheet is hidden too
            listRange.setFolderScope(true);
            listWs.addNamedRange(listRange, namedRange);


            // add cell with name of "named range" to retrieve
            ws.value(0, 0, "VALUES");

            String formula = "INDIRECT($A$1)";

            ListFormulaDataValidation listFormulaDataValidation = ws.range(0, 1, 100, 1).validateWithListByFormula(formula);
            listFormulaDataValidation
                .allowBlank(false)
                .error(errMsg)
                .errorTitle(errTitle)
                .errorStyle(DataValidationErrorStyle.WARNING)
                .showErrorMessage(true);
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getNumberOfSheets()).isEqualTo(2);

        XSSFSheet xwsValues = xwb.getSheet(worksheetWithListValues);
        // check visibility of sheet contains value list
        assertThat(xwb.getSheetVisibility(xwb.getSheetIndex(xwsValues))).isEqualTo(SheetVisibility.HIDDEN);

        // check the named range and its reference
        XSSFName xssfName = xwb.getName(namedRange);
        xssfName.getRefersToFormula().equals("'Lists'!$A$1:$A$2");
        // check that the named range has a global scope and not a reference to the local sheet
        assertThat(xssfName.getSheetIndex()).isEqualTo(-1);

        XSSFSheet xws = xwb.getSheet(mainWorksheet);

        // check number of data validation of main worksheet
        assertThat(xws.getDataValidations().size()).isEqualTo(1);

        XSSFDataValidation dataValidation = xws.getDataValidations().get(0);

        assertThat(dataValidation.getEmptyCellAllowed()).isFalse();
        assertThat(dataValidation.getErrorBoxText()).isEqualTo(errMsg);
        assertThat(dataValidation.getErrorBoxTitle()).isEqualTo(errTitle);
        assertThat(dataValidation.getErrorStyle()).isEqualTo(ErrorStyle.WARNING);
        assertThat(dataValidation.getShowErrorBox()).isTrue();
        assertThat(dataValidation.getSuppressDropDownArrow()).isTrue();
        assertThat(dataValidation.getRegions().getCellRangeAddresses().length).isEqualTo(1);

        CellRangeAddress cellRangeAddress = dataValidation.getRegions().getCellRangeAddress(0);
        assertThat(cellRangeAddress.getFirstColumn()).isEqualTo(1);
        assertThat(cellRangeAddress.getLastColumn()).isEqualTo(1);
        assertThat(cellRangeAddress.getFirstRow()).isEqualTo(0);
        assertThat(cellRangeAddress.getLastRow()).isEqualTo(100);


        DataValidationConstraint validationConstraint = dataValidation.getValidationConstraint();
        assertThat(validationConstraint.getFormula1().toLowerCase()).isEqualToIgnoringCase("INDIRECT($A$1)");
        assertThat(validationConstraint.getValidationType()).isEqualTo(DataValidationConstraint.ValidationType.LIST);

    }

    @Test
    void listFormulaValidationPreservesDropdownOptionsWithXmlCharacters() throws IOException {
        String formula = "\"Research & Development,Sales < East\"";
        byte[] data = writeWorkbook(wb -> {
            Worksheet sheet = wb.newWorksheet("Entry");
            sheet.range(1, 2, 5, 2).validateWithListByFormula(formula);
        });

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            assertThat(workbook.getSheetAt(0).getDataValidations()).singleElement().satisfies(validation -> {
                DataValidationConstraint constraint = validation.getValidationConstraint();
                assertThat(constraint.getFormula1()).isEqualTo(formula);
                assertThat(constraint.getExplicitListValues())
                        .containsExactly("Research & Development", "Sales < East");
            });
        }
    }

    @Test
    void canHideSheet() throws IOException {

        byte[] data = writeWorkbook(wb -> {
            wb.newWorksheet("Worksheet 1");
            Worksheet ws = wb.newWorksheet("Worksheet 2");
            ws.setVisibilityState(VisibilityState.HIDDEN);
            ws = wb.newWorksheet("Worksheet 3");
            ws.setVisibilityState(VisibilityState.VERY_HIDDEN);
            ws = wb.newWorksheet("Worksheet 4");
            ws.setVisibilityState(VisibilityState.VISIBLE);
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        assertThat(xwb.getSheetVisibility(0)).isEqualTo(SheetVisibility.VISIBLE);
        assertThat(xwb.getSheetVisibility(1)).isEqualTo(SheetVisibility.HIDDEN);
        assertThat(xwb.getSheetVisibility(2)).isEqualTo(SheetVisibility.VERY_HIDDEN);
        assertThat(xwb.getSheetVisibility(3)).isEqualTo(SheetVisibility.VISIBLE);
    }

    @Test
    void canHideColumns() throws Exception {

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.hideColumn(1);
            ws.hideColumn(3);

            ws.value(0, 1, "val1");
            ws.value(0, 2, "val2");
            ws.value(0, 3, "val3");
            ws.value(0, 4, "val4");
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);

        assertTrue(xws.isColumnHidden(1), "Column 1 should be hidden");
        assertFalse(xws.isColumnHidden(2), "Column 2 should be visible");
        assertTrue(xws.isColumnHidden(3), "Column 3 should be hidden");
        assertFalse(xws.isColumnHidden(4), "Column 4 should be visible");
    }

    @Test
    void shouldHaveCorrectlyHashedPassword() throws IOException {

        final String password = "HorriblePassword";
        final String wrongPassword = "ThisIsNotThePassword";

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.protect(password);
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);

        // The valid password should be valid
        assertTrue(xws.validateSheetPassword(password));

        // The wrong password should be invalid
        assertFalse(xws.validateSheetPassword(wrongPassword));
    }

    @Test
    void shouldSetAllDefaultSheetProtectionOptions() throws IOException {

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.protect("HorriblePassword");
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);

        // Only the defaults are locked.
        assertThat(xws.isAutoFilterLocked()).isTrue();
        assertThat(xws.isDeleteColumnsLocked()).isTrue();
        assertThat(xws.isDeleteRowsLocked()).isTrue();
        assertThat(xws.isFormatCellsLocked()).isTrue();
        assertThat(xws.isFormatColumnsLocked()).isTrue();
        assertThat(xws.isFormatRowsLocked()).isTrue();
        assertThat(xws.isInsertColumnsLocked()).isTrue();
        assertThat(xws.isInsertHyperlinksLocked()).isTrue();
        assertThat(xws.isInsertRowsLocked()).isTrue();
        assertThat(xws.isPivotTablesLocked()).isTrue();
        assertThat(xws.isSortLocked()).isTrue();
        assertThat(xws.isSheetLocked()).isTrue();

        // The rest is not locked
        assertThat(xws.isObjectsLocked()).isFalse();
        assertThat(xws.isScenariosLocked()).isFalse();
        assertThat(xws.isSelectLockedCellsLocked()).isFalse();
        assertThat(xws.isSelectUnlockedCellsLocked()).isFalse();
    }

    @Test
    void shouldSetSpecificSheetProtectionOptions() throws IOException {

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.protect("HorriblePassword", SHEET, DELETE_ROWS, OBJECTS);
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);

        // Three are locked
        assertThat(xws.isSheetLocked()).isTrue();
        assertThat(xws.isDeleteRowsLocked()).isTrue();
        assertThat(xws.isObjectsLocked()).isTrue();

        // The rest is not locked
        assertThat(xws.isAutoFilterLocked()).isFalse();
        assertThat(xws.isDeleteColumnsLocked()).isFalse();
        assertThat(xws.isFormatCellsLocked()).isFalse();
        assertThat(xws.isFormatColumnsLocked()).isFalse();
        assertThat(xws.isFormatRowsLocked()).isFalse();
        assertThat(xws.isInsertColumnsLocked()).isFalse();
        assertThat(xws.isInsertHyperlinksLocked()).isFalse();
        assertThat(xws.isInsertRowsLocked()).isFalse();
        assertThat(xws.isPivotTablesLocked()).isFalse();
        assertThat(xws.isSortLocked()).isFalse();
        assertThat(xws.isScenariosLocked()).isFalse();
        assertThat(xws.isSelectLockedCellsLocked()).isFalse();
        assertThat(xws.isSelectUnlockedCellsLocked()).isFalse();
    }

    @Test
    void canProtectCells() throws Exception {

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");

            // Protect the sheet
            ws.protect("HorriblePassword");

            ws.value(0, 1, "val1");
            ws.style(0, 1)
                    .protectionOption(ProtectionOption.LOCKED, true).set();

            ws.value(0, 2, "val2");
            ws.style(0, 2)
                    .protectionOption(ProtectionOption.HIDDEN, true).set();

            ws.value(0, 3, "val3");
            ws.style(0, 3)
                    .protectionOption(ProtectionOption.LOCKED, false).set();

            ws.value(0, 4, "val4");
            ws.style(0, 4)
                    .protectionOption(ProtectionOption.LOCKED, false)
                    .protectionOption(ProtectionOption.HIDDEN, false).set();
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);

        assertFalse(xws.getRow(0).getCell(1).getCellStyle().getHidden(), "Cell (0, 1) should NOT be hidden");
        assertTrue(xws.getRow(0).getCell(1).getCellStyle().getLocked(), "Cell (0, 1) should be locked");

        assertTrue(xws.getRow(0).getCell(2).getCellStyle().getLocked(), "Cell (0, 2) should be locked (by default)");
        assertTrue(xws.getRow(0).getCell(2).getCellStyle().getHidden(), "Cell (0, 2) should be hidden");

        assertFalse(xws.getRow(0).getCell(3).getCellStyle().getHidden(), "Cell (0, 3) should NOT be hidden");
        assertFalse(xws.getRow(0).getCell(3).getCellStyle().getLocked(), "Cell (0, 3) should NOT be locked");

        assertFalse(xws.getRow(0).getCell(4).getCellStyle().getLocked(), "Cell (0, 4) should NOT be locked");
        assertFalse(xws.getRow(0).getCell(4).getCellStyle().getHidden(), "Cell (0, 4) should NOT be hidden");
    }

    @Test
    void comments() throws IOException {
        final String commentText01 = "this is a comment <&>";
        final String commentText32 = "another comment";
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.setZoom(120);
            ws.value(0, 1, "cell value");
            ws.comment(0, 1, commentText01);
            ws.comment(3, 2, commentText32);
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        assertEquals(
                "B1: this is a comment <&>\n" +
                        "C4: another comment",
                xws.getCellComments().entrySet().stream()
                        .map(e -> e.getKey() + ": " + e.getValue().getString())
                        .collect(Collectors.joining("\n"))
        );
        XSSFComment cellComment = xws.getRow(0).getCell(1).getCellComment();
        assertNotNull(cellComment, "Comment should NOT be null");
        assertEquals(
                commentText01,
                String.valueOf(cellComment.getString())
        );
    }

    @Test
    void hideGridLines() throws IOException {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.hideGridLines();
        });

        assertFalse(isWorkSheetDisplayingGridLines(data));
    }

    @Test
    void showGridLinesByDefault() throws IOException {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
        });

        assertTrue(isWorkSheetDisplayingGridLines(data));
    }

    @Test
    void readsWithZoomSet() throws IOException {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.setZoom(120);
            ws.value(0, 1, "cell value");
        });

        // Check generated workbook with Apache POI
        // There's no API in POI to read zoom, so just checking if the sheet is not corrupted
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        String value = xws.getRow(0).getCell(1).getStringCellValue();
        assertEquals("cell value", value);
    }

    private static boolean isWorkSheetDisplayingGridLines(byte[] data) throws IOException {
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        return xws.isDisplayGridlines();
    }

    @Test
    void hasValidNamedRange() throws Exception {

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.value(0, 1, "column 1");
            ws.value(0, 2, "column 2");
            ws.value(0, 3, "column 3");
            ws.value(1, 1, "value 1");
            ws.value(1, 2, "value 2");
            ws.value(1, 3, "value 3");
            ws.range(0, 0, 1, 3).setName("col names");
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        // Fetch the XSSF Name object
        XSSFName name = xwb.getName("col names");
        String formula = name.getRefersToFormula();

        assertTrue(name != null);
        assertTrue(name.getNameName().equals("col names"));
        assertTrue(formula.equals("'Worksheet 1'!$A$1:$D$2"));
    }

    @Test
    void hasValidCellConditionalFormatting() throws Exception {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.style(0, 0).fillColor("FF8800").set(new ConditionalFormattingExpressionRule("LENB(A1)>1", true));
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        // Fetch the XSSF Conditional Formatting
        XSSFSheetConditionalFormatting shtCondFmt = xws.getSheetConditionalFormatting();
        int numCondFmts = shtCondFmt.getNumConditionalFormattings();
        XSSFConditionalFormatting condFmt = shtCondFmt.getConditionalFormattingAt(0);
        int numRules = condFmt.getNumberOfRules();
        XSSFConditionalFormattingRule condFmtRule = condFmt.getRule(0);
        int numRanges = condFmt.getFormattingRanges().length;
        CellRangeAddress cellRange = condFmt.getFormattingRanges()[0];

        assertTrue(numCondFmts == 1);
        assertTrue(numRules == 1);
        assertTrue(numRanges == 1);
        assertTrue(condFmtRule.getFormula1().equals("LENB(A1)>1"));
        assertTrue(condFmtRule.getPatternFormatting().getFillBackgroundColorColor().getARGBHex().equals("FFFF8800"));
        assertTrue(cellRange.formatAsString().equals("A1"));
    }

    @Test
    void conditionalFormattingExpressionIsEscaped() throws Exception {
        String formula = "IF(A1<5,A1&\"x\",\"\")";
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.style(0, 0).fillColor("FF8800").set(new ConditionalFormattingExpressionRule(formula, true));
        });

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            XSSFConditionalFormattingRule rule = workbook.getSheetAt(0)
                    .getSheetConditionalFormatting().getConditionalFormattingAt(0).getRule(0);
            assertEquals(formula, rule.getFormula1());
        }
    }

    @Test
    void hasValidRangeConditionalFormatting() throws Exception {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.range(0, 0, 1, 2).style().fillColor("FF8800").set(new ConditionalFormattingExpressionRule("LENB(A1)>1", true));
        });

        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        // Fetch the XSSF Conditional Formatting
        XSSFSheetConditionalFormatting shtCondFmt = xws.getSheetConditionalFormatting();
        int numCondFmts = shtCondFmt.getNumConditionalFormattings();
        XSSFConditionalFormatting condFmt = shtCondFmt.getConditionalFormattingAt(0);
        int numRules = condFmt.getNumberOfRules();
        XSSFConditionalFormattingRule condFmtRule = condFmt.getRule(0);
        int numRanges = condFmt.getFormattingRanges().length;
        CellRangeAddress cellRange = condFmt.getFormattingRanges()[0];

        assertTrue(numCondFmts == 1);
        assertTrue(numRules == 1);
        assertTrue(numRanges == 1);
        assertTrue(condFmtRule.getFormula1().equals("LENB(A1)>1"));
        assertTrue(condFmtRule.getPatternFormatting().getFillBackgroundColorColor().getARGBHex().equals("FFFF8800"));
        assertTrue(cellRange.formatAsString().equals("A1:C2"));
    }

    @ParameterizedTest
    @CsvSource(value = {
            "A1<A2|true",
            "A1&A2=\"\"|false",
            "A1=\"&lt;\"|true",
            "SUM(A1:A3)>0|false"
    }, delimiter = '|')
    void conditionalFormattingPreservesFormula(String formula, boolean stopIfTrue) throws Exception {
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Worksheet 1");
            ws.range(0, 0, 1, 2).style().fillColor("FF8800")
                    .set(new ConditionalFormattingExpressionRule(formula, stopIfTrue));
        });

        try (XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            XSSFSheetConditionalFormatting sheetFormatting = xwb.getSheetAt(0).getSheetConditionalFormatting();
            assertThat(sheetFormatting.getNumConditionalFormattings()).isEqualTo(1);
            XSSFConditionalFormatting formatting = sheetFormatting.getConditionalFormattingAt(0);
            assertThat(formatting.getNumberOfRules()).isEqualTo(1);
            assertThat(formatting.getFormattingRanges()).hasSize(1);
            assertThat(formatting.getFormattingRanges()[0].formatAsString()).isEqualTo("A1:C2");
            XSSFConditionalFormattingRule rule = formatting.getRule(0);
            assertThat(rule.getFormula1()).isEqualTo(formula);
            assertThat(rule.getStopIfTrue()).isEqualTo(stopIfTrue);
            assertThat(rule.getPatternFormatting().getFillBackgroundColorColor().getARGBHex()).isEqualTo("FFFF8800");
        }
    }

    @Test
    void checkWorksheetNameEscaping() throws Exception {
        String worksheetName = "A&B";
        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet(worksheetName);
            ws.setAutoFilter(0, 1, 0, 10);
            ws.repeatCols(0);
            ws.repeatRows(0);
        });
        // Check generated workbook with Apache POI
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        CTAutoFilter autoFilter = xws.getCTWorksheet().getAutoFilter();
        assertEquals("B1:K1", autoFilter.getRef());
        CellRangeAddress repeatingRows = xws.getRepeatingRows();
        assertEquals("1:1", repeatingRows.formatAsString());
        CellRangeAddress repeatingCols = xws.getRepeatingColumns();
        assertEquals("A:A", repeatingCols.formatAsString());
        assertEquals(worksheetName, xws.getSheetName());
    }

    @Test
    void writesDeclaredWorksheetDimensionAcrossFlushes() throws IOException {
        byte[] data = writeWorkbook(wb -> {
            Worksheet sheet = wb.newWorksheet("Streamed");
            sheet.setDimension(2, 3, 7, 5);
            assertThrows(IllegalArgumentException.class, () -> sheet.setDimension(0, 0, Worksheet.MAX_ROWS, 5));
            sheet.value(2, 3, 7);
            assertDoesNotThrow(sheet::flush);
            assertThrows(IllegalStateException.class, () -> sheet.setDimension(2, 3, 9, 5));
            sheet.value(7, 5, 42);
        });

        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            XSSFSheet sheet = workbook.getSheetAt(0);
            assertEquals("D3:F8", sheet.getCTWorksheet().getDimension().getRef());
            assertEquals(7, sheet.getRow(2).getCell(3).getNumericCellValue());
            assertEquals(42, sheet.getRow(7).getCell(5).getNumericCellValue());
        }
    }

    @Test
    void usesDefaultWorksheetDimensionWhenUnset() throws IOException {
        byte[] data = writeWorkbook(wb -> wb.newWorksheet("Default").value(2, 3, 7));
        try (XSSFWorkbook workbook = new XSSFWorkbook(new ByteArrayInputStream(data))) {
            assertEquals("A1", workbook.getSheetAt(0).getCTWorksheet().getDimension().getRef());
        }
    }

    @Test
    void testFreezePaneWithDoubleDigitColumn() throws IOException {
        byte[] data = writeWorkbook(wb -> {
            Worksheet worksheet1 = wb.newWorksheet("Sheet1");
            worksheet1.freezePane(27, 2);
        });
        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFSheet xws = xwb.getSheetAt(0);
        assertEquals(27, xws.getPaneInformation().getVerticalSplitLeftColumn());
    }

    @Test
    void richInlineStringPreservesPerRunFormatting() throws IOException {
        RichText rt = RichText.builder()
                .run("Pickable (A)")
                    .fontSize(11).fontName("Calibri").fontColor("FF000000")
                    .end()
                .run("\n*Direct contract only")
                    .bold().fontSize(11).fontName("Calibri").fontColor("FF70AD47")
                    .end()
                .build();

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.inlineString(0, 0, rt);
        });

        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFCell cell = xwb.getSheetAt(0).getRow(0).getCell(0);
        XSSFRichTextString rts = cell.getRichStringCellValue();

        assertEquals("Pickable (A)\n*Direct contract only", rts.getString());
        assertEquals(2, rts.numFormattingRuns());

        XSSFFont run0Font = rts.getFontOfFormattingRun(0);
        assertFalse(run0Font.getBold(), "first run is not bold");

        XSSFFont run1Font = rts.getFontOfFormattingRun(1);
        assertTrue(run1Font.getBold(), "second run is bold");
        byte[] run1Rgb = run1Font.getXSSFColor().getRGB();
        assertNotNull(run1Rgb);
        assertEquals((byte) 0x70, run1Rgb[run1Rgb.length - 3]);
        assertEquals((byte) 0xAD, run1Rgb[run1Rgb.length - 2]);
        assertEquals((byte) 0x47, run1Rgb[run1Rgb.length - 1]);
    }

    @Test
    void richInlineStringPreservesLeadingAndTrailingWhitespace() throws IOException {
        RichText rt = RichText.builder()
                .run("  leading and trailing  ").bold().end()
                .build();

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.inlineString(0, 0, rt);
        });

        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFCell cell = xwb.getSheetAt(0).getRow(0).getCell(0);
        assertEquals("  leading and trailing  ", cell.getRichStringCellValue().getString());
    }

    @Test
    void richInlineStringWithoutAnyFormattingPropertiesEmitsBareRun() throws IOException {
        RichText rt = RichText.builder()
                .run("plain a").end()
                .run("plain b").end()
                .build();

        byte[] data = writeWorkbook(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.inlineString(0, 0, rt);
        });

        XSSFWorkbook xwb = new XSSFWorkbook(new ByteArrayInputStream(data));
        XSSFCell cell = xwb.getSheetAt(0).getRow(0).getCell(0);
        assertEquals("plain aplain b", cell.getRichStringCellValue().getString());
    }

}
