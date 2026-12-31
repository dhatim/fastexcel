package org.dhatim.fastexcel.reader;

import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import static org.assertj.core.api.Assertions.assertThat;

class StylesPartTest {
    private static final String MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final String CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    @Test
    void readsWorkbookWithoutStylesPart() throws IOException {
        Cell cell = readFirstCell("<c r=\"A1\"><v>42</v></c>", null);
        assertThat(cell.getRawValue()).isEqualTo("42");
        assertThat(cell.getDataFormatId()).isNull();
        assertThat(cell.getDataFormatString()).isNull();
    }

    @Test
    void differentialFormatDoesNotReplaceCellFormat() throws IOException {
        Cell cell = readFirstCell("<c r=\"A1\" s=\"0\"><v>42</v></c>",
                "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.000\"/></numFmts>"
                        + "<cellXfs count=\"1\"><xf numFmtId=\"164\"/></cellXfs>"
                        + "<dxfs count=\"1\"><dxf><numFmt numFmtId=\"164\" formatCode=\"yyyy\"/></dxf></dxfs>");
        assertThat(cell.getDataFormatId()).isEqualTo(164);
        assertThat(cell.getDataFormatString()).isEqualTo("0.000");
    }

    private static Cell readFirstCell(String cell, String styles) throws IOException {
        byte[] xlsx = workbook(cell, styles);
        try (ReadableWorkbook workbook = new ReadableWorkbook(new ByteArrayInputStream(xlsx),
                new ReadingOptions(true, false))) {
            return workbook.getFirstSheet().read().get(0).getCell(0);
        }
    }

    private static byte[] workbook(String cell, String styles) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (ZipOutputStream zip = new ZipOutputStream(out)) {
            entry(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"" + CONTENT_TYPE + "sheet.main+xml\"/>"
                    + (styles == null ? "" : "<Override PartName=\"/xl/styles.xml\" ContentType=\"" + CONTENT_TYPE + "styles+xml\"/>")
                    + "</Types>");
            entry(zip, "xl/workbook.xml", "<workbook xmlns=\"" + MAIN + "\" "
                    + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                    + "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            entry(zip, "xl/_rels/workbook.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
            entry(zip, "xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + MAIN + "\"><sheetData><row r=\"1\">"
                    + cell + "</row></sheetData></worksheet>");
            if (styles != null) {
                entry(zip, "xl/styles.xml", "<styleSheet xmlns=\"" + MAIN + "\">" + styles + "</styleSheet>");
            }
        }
        return out.toByteArray();
    }

    private static void entry(ZipOutputStream zip, String name, String content) throws IOException {
        zip.putNextEntry(new ZipEntry(name));
        zip.write(content.getBytes(StandardCharsets.UTF_8));
        zip.closeEntry();
    }
}
