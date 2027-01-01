package org.dhatim.fastexcel.reader;

import org.apache.poi.util.IOUtils;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.function.UnaryOperator;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.junit.jupiter.api.Assertions.fail;

class StrictWorkbookTest {
    private static final String MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final String STRICT_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    private static final String STRICT_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    @Test
    void reportsStrictWorkbookOnOpen() throws IOException {
        try (ReadableWorkbook ignored = workbook(xml -> xml.replace(MAIN, STRICT_MAIN)
                .replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", STRICT_REL))) {
            fail("Expected an error before reading any rows");
        } catch (ExcelReaderException e) {
            assertThat(e).hasMessageContaining("Strict OOXML").hasMessageContaining("Transitional");
        }
    }

    @ParameterizedTest
    @ValueSource(strings = {MAIN, STRICT_MAIN})
    void reportsOnlyTheStrictSheetWithoutChangingIndexes(String namespace) throws IOException {
        String first = "<sheet name=\"Fruit Data\" r:id=\"rId3\" sheetId=\"1\"/>";
        String wrapped = "<addon:keep xmlns:link=\"" + STRICT_REL + "\">"
                + first.replace("r:id", "link:id") + "</addon:keep>";
        try (ReadableWorkbook wb = workbook(xml -> xml.replace(MAIN, namespace)
                .replace("mc:Ignorable=\"addon\"", "mc:Ignorable=\"addon\" mc:ProcessContent=\"addon:keep\"")
                .replace("activeTab=\"0\"", "activeTab=\"1\"").replace(first, wrapped))) {
            assertThat(wb.getSheets()).extracting(Sheet::getName).containsExactly("Fruit Data", "Color Mix");
            assertThat(wb.getFirstSheet().getId()).isNull();
            assertThatThrownBy(wb.getFirstSheet()::openStream).isInstanceOf(ExcelReaderException.class)
                    .hasMessageContaining("Strict OOXML").hasMessageContaining("Fruit Data");
            DefinedName color = wb.getDefinedNames().get(1);
            assertThat(color.getName()).isEqualTo("ColorChoice");
            Sheet second = wb.getSheet(color.getLocalSheetIndex().getAsInt()).get();
            assertThat(second.getIndex()).isEqualTo(1);
            assertThat(wb.getActiveSheet().get()).isSameAs(second);
            assertThat(second.read().get(0).getCell(2).asString()).isEqualTo("blue");
        }
    }

    @Test
    void prefersAnExistingTransitionalId() throws IOException {
        try (ReadableWorkbook wb = workbook(xml -> xml.replace("r:id=\"rId3\"",
                "r:id=\"rId3\" xmlns:s=\"" + STRICT_REL + "\" s:id=\"rId4\""))) {
            assertThat(wb.getFirstSheet().getId()).isEqualTo("rId3");
            assertThat(wb.getFirstSheet().read()).extracting(row -> row.getCell(1).asString())
                    .containsExactly("pear", "plum");
        }
    }

    @Test
    void missingIdKeepsTheOriginalErrorAtReadTime() throws IOException {
        try (ReadableWorkbook wb = workbook(xml -> xml.replace("r:id=\"rId3\"", ""))) {
            assertThatThrownBy(wb.getFirstSheet()::read).isInstanceOf(ExcelReaderException.class)
                    .hasMessage("Sheet#0 'Fruit Data' is missing an entry in workbook rels (for id: 'null')");
        }
    }

    private static ReadableWorkbook workbook(UnaryOperator<String> edit) throws IOException {
        ByteArrayOutputStream bytes = new ByteArrayOutputStream();
        // All entries in this two-sheet fixture are UTF-8 XML.
        try (ZipInputStream in = new ZipInputStream(Resources.open("/xlsx/defined-names-ignorable-child.xlsx"));
                ZipOutputStream out = new ZipOutputStream(bytes)) {
            ZipEntry entry;
            while ((entry = in.getNextEntry()) != null) {
                String xml = new String(IOUtils.toByteArray(in), StandardCharsets.UTF_8);
                out.putNextEntry(new ZipEntry(entry.getName()));
                out.write(edit.apply(xml).getBytes(StandardCharsets.UTF_8));
                out.closeEntry();
            }
        }
        return new ReadableWorkbook(new ByteArrayInputStream(bytes.toByteArray()));
    }
}
