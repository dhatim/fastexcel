package org.dhatim.fastexcel.reader;

import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.time.LocalDateTime;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

class DateCellTest {

    @ParameterizedTest
    @CsvSource({
            "2021-03-04,              2021-03-04T00:00,     false",
            "2021-03-04T05:06:07.008, 2021-03-04T05:06:07.008, false",
            "2021-03-04T05:06:07Z,    2021-03-04T05:06:07,  false",
            "1900-01-15,              1900-01-15T00:00,     false",
            "1900-03-01,              1900-03-01T00:00,     false",
            "12:00:00,                1899-12-31T12:00,     false",
            "2021-03-04T23:59:59.999, 2021-03-04T23:59:59.999, true",
    })
    void readsIso8601DateCells(String text, String expected, boolean date1904) throws IOException {
        Row row = read("<c r=\"A3\" t=\"d\"><v>" + text + "</v></c>", date1904, false);
        Cell cell = row.getCell(0);
        assertEquals(CellType.NUMBER, cell.getType());
        assertEquals(text, cell.getRawValue());
        assertEquals(LocalDateTime.parse(expected), cell.asDate());
    }

    @Test
    void exposesTheSerialNumberOfADateCell() throws IOException {
        Row row = read("<c r=\"A3\" t=\"d\"><v>2021-03-04T12:00:00</v></c>", false, false);
        assertEquals(0, new BigDecimal("44259.5").compareTo(row.getCell(0).asNumber()));
    }

    @Test
    void treatsAnInvalidDateLikeOtherParseErrors() throws IOException {
        String cell = "<c r=\"A3\" t=\"d\"><v>yesterday</v></c>";
        assertThrows(ExcelReaderException.class, () -> read(cell, false, false));
        assertEquals(CellType.ERROR, read(cell, false, true).getCell(0).getType());
    }

    private static Row read(String cell, boolean date1904, boolean lenient) throws IOException {
        ByteArrayInputStream input = new ByteArrayInputStream(workbook(cell, date1904));
        try (ReadableWorkbook workbook = new ReadableWorkbook(input, new ReadingOptions(false, lenient))) {
            return workbook.getFirstSheet().read().get(0);
        }
    }

    private static byte[] workbook(String cells, boolean date1904) throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(output)) {
            entry(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                    + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                    + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>");
            entry(zip, "_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            entry(zip, "xl/workbook.xml", "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                    + "" + (date1904 ? "<workbookPr date1904=\"1\"/>" : "") + "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            entry(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            entry(zip, "xl/worksheets/sheet1.xml", "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"3\">"
                    + cells + "</row></sheetData></worksheet>");
        }
        return output.toByteArray();
    }

    private static void entry(ZipOutputStream zip, String name, String xml) throws IOException {
        zip.putNextEntry(new ZipEntry(name));
        zip.write(xml.getBytes(StandardCharsets.UTF_8));
        zip.closeEntry();
    }
}
