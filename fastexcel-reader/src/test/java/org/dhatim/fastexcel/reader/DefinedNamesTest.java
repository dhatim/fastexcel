/*
 * Copyright 2016 Dhatim.
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */
package org.dhatim.fastexcel.reader;

import org.apache.poi.xssf.usermodel.XSSFName;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.xmlbeans.XmlCursor;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTExtension;

import javax.xml.namespace.QName;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.List;
import java.util.OptionalInt;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatThrownBy;
import static org.assertj.core.api.Assertions.tuple;
import static org.dhatim.fastexcel.reader.Resources.open;

class DefinedNamesTest {
    @Test
    void readsWorkbookAndSheetNamesBeforeReadingRows() throws IOException {
        try (XSSFWorkbook source = new XSSFWorkbook()) {
            source.createSheet("Fruit Data").createRow(1).createCell(1).setCellValue("pear");
            source.createSheet("Baker's Colors").createRow(2).createCell(2).setCellValue("blue");
            source.getCTWorkbook().getSheets().getSheetArray(0).setSheetId(9);
            source.getCTWorkbook().getSheets().getSheetArray(1).setSheetId(15);

            String fruit = "'Fruit Data'!$B$2:$B$3";
            String color = "'Baker''s Colors'!$C$3";
            String union = fruit + "," + color;
            String constant = "\"梨 & Blue\"";
            defineName(source, "Choice", -1, union);
            defineName(source, "Choice", 0, fruit);
            defineName(source, "Choice", 1, color);
            defineName(source, "Caption", -1, constant);

            try (ReadableWorkbook reader = read(source)) {
                List<DefinedName> names = reader.getDefinedNames();
                assertThat(names)
                        .extracting(DefinedName::getName, DefinedName::getLocalSheetIndex, DefinedName::getFormula)
                        .containsExactly(
                                tuple("Choice", OptionalInt.empty(), union),
                                tuple("Choice", OptionalInt.of(0), fruit),
                                tuple("Choice", OptionalInt.of(1), color),
                                tuple("Caption", OptionalInt.empty(), constant));
                assertThatThrownBy(names::clear).isInstanceOf(UnsupportedOperationException.class);

                int sheetIndex = names.get(2).getLocalSheetIndex().getAsInt();
                Sheet sheet = reader.getSheet(sheetIndex).get();
                assertThat(sheet.getName()).isEqualTo("Baker's Colors");
                assertThat(sheet.read().get(0).getCell(2).asString()).isEqualTo("blue");
            }
        }
    }

    @Test
    void readsWorkbookWithoutDefinedNames() throws IOException {
        try (XSSFWorkbook source = new XSSFWorkbook()) {
            source.createSheet();

            try (ReadableWorkbook reader = read(source)) {
                assertThat(reader.getDefinedNames()).isEmpty();
            }
        }
    }

    @ParameterizedTest
    @ValueSource(strings = {
            "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    })
    void keepsStandardNamesWhenAnExtensionContainsNames(String extensionNamespace) throws IOException {
        try (XSSFWorkbook source = new XSSFWorkbook()) {
            source.createSheet("Fruit");
            defineName(source, "FruitChoice", -1, "Fruit!$A$1");

            CTExtension extension = source.getCTWorkbook().addNewExtLst().addNewExt();
            extension.setUri("urn:fastexcel:test");
            try (XmlCursor cursor = extension.newCursor()) {
                cursor.toEndToken();
                cursor.beginElement(new QName(extensionNamespace, "definedNames"));
                cursor.beginElement(new QName(extensionNamespace, "definedName"));
                cursor.insertAttributeWithValue("name", "FruitChoice");
            }

            try (ReadableWorkbook reader = read(source)) {
                assertThat(reader.getDefinedNames())
                        .extracting(DefinedName::getFormula)
                        .containsExactly("Fruit!$A$1");
            }
        }
    }

    @ParameterizedTest
    @ValueSource(strings = {"defined-names-with-whitespace.xlsx", "defined-names-ignorable-child.xlsx"})
    void readsDefinedNamesWithOptionalXmlMetadata(String workbook) throws IOException {
        try (InputStream source = open("/xlsx/" + workbook);
                ReadableWorkbook reader = new ReadableWorkbook(source)) {
            assertThat(reader.getDefinedNames())
                    .extracting(DefinedName::getName, DefinedName::getLocalSheetIndex)
                    .containsExactly(
                            tuple("BookFruit", OptionalInt.empty()),
                            tuple("ColorChoice", OptionalInt.of(1)));
        }
    }

    private static void defineName(XSSFWorkbook workbook, String label, int sheetIndex, String formula) {
        XSSFName name = workbook.createName();
        if (sheetIndex >= 0) {
            name.setSheetIndex(sheetIndex);
        }
        name.setNameName(label);
        name.setRefersToFormula(formula);
    }

    private static ReadableWorkbook read(XSSFWorkbook source) throws IOException {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        source.write(output);
        return new ReadableWorkbook(new ByteArrayInputStream(output.toByteArray()));
    }
}
