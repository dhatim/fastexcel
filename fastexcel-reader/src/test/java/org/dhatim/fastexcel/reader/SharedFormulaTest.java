package org.dhatim.fastexcel.reader;

import org.apache.poi.xssf.usermodel.XSSFName;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCellFormula;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellFormulaType;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.List;

import static org.junit.jupiter.api.Assertions.assertEquals;

class SharedFormulaTest {

    private static final int FIRST_COLUMN = 3;
    private static final int SIZE = 3;

    @ParameterizedTest
    @ValueSource(strings = {
            // functions with digits in their name
            "ATAN2(A1,B1)",
            "DAYS360(A1,B1)",
            "SUMX2MY2(A1:A2,B1:B2)",
            "HEX2DEC(A1)",
            "ROUND(LOG10(ABS(A1)+1),2)",
            // defined names, also the ones that would be a cell if the grid did not end at XFD1048576
            "A1*RATE2024",
            "A1*YTD2024",
            "A1*XFE1",
            "A1*T0",
            "A1*ABC1048577",
            "A1*ID12345678901",
            "A1*\\Q1",
            "A1*\u00c9TAT1",
            // cell references
            "$A1*A$1+$B$1",
            "SUM(A1:B2)",
            "SUM(A1 A1:B2)",
            "XFA1048574+1",
            "IF(A1=\"A1\",\"it's B2\",\"say \"\"C3\"\" \"&A1)"
    })
    void expandsLikePoi(String formula) throws IOException {
        byte[] xlsx = workbookWithSharedFormula(formula);
        try (ReadableWorkbook workbook = new ReadableWorkbook(new ByteArrayInputStream(xlsx));
             XSSFWorkbook poi = new XSSFWorkbook(new ByteArrayInputStream(xlsx))) {
            List<Row> rows = workbook.getFirstSheet().read();
            for (int r = 0; r < SIZE; r++) {
                for (int c = FIRST_COLUMN; c < FIRST_COLUMN + SIZE; c++) {
                    Cell cell = rows.get(r).getCell(c);
                    assertEquals(poi.getSheetAt(0).getRow(r).getCell(c).getCellFormula(), cell.getFormula(),
                            () -> cell.getAddress().toString());
                }
            }
        }
    }

    // POI cannot be compared here: it drops sheet names, turns tables and whole rows into ranges, writes 1E3 as 1000
    // and rejects names with combining characters. Excel puts a sheet name like Q1 in quotes, other tools may not.
    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
            "'Q1'!A1+A1                  | 'Q1'!C3+C3",
            "'It''s Q1'!A1               | 'It''s Q1'!C3",
            "'5\" Q1'!A1&\"A1\"          | '5\" Q1'!C3&\"A1\"",
            "Q1!A1                       | Q1!C3",
            "DATA1!A1                    | DATA1!C3",
            "SUM(Table1[Q1])*A1          | SUM(Table1[Q1])*C3",
            "Table1[[#This Row],[Q1]]*A1 | Table1[[#This Row],[Q1]]*C3",
            "SUM(Table1[Q1 ']A1])*A1     | SUM(Table1[Q1 ']A1])*C3",
            "A1*\u0e17\u0e35\u0e48Q1        | C3*\u0e17\u0e35\u0e48Q1",
            "A1*1E3                      | C3*1E3",
            "SUM($1:$2)*A1               | SUM($1:$2)*C3"
    })
    void shiftsNothingButCellReferences(String formula, String expected) throws IOException {
        byte[] xlsx = workbookWithSharedFormula(formula);
        try (ReadableWorkbook workbook = new ReadableWorkbook(new ByteArrayInputStream(xlsx))) {
            assertEquals(expected, workbook.getFirstSheet().read().get(2).getCell(FIRST_COLUMN + 2).getFormula());
        }
    }

    /**
     * The way Excel stores a filled formula: D1 has the text, the other cells up to F3 only refer to it.
     */
    private static byte[] workbookWithSharedFormula(String formula) throws IOException {
        try (XSSFWorkbook workbook = new XSSFWorkbook(); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            XSSFSheet sheet = workbook.createSheet("Sheet1");
            for (String name : new String[]{"RATE2024", "YTD2024", "XFE1", "T0", "ABC1048577", "ID12345678901", "\\Q1", "\u00c9TAT1"}) {
                XSSFName definedName = workbook.createName();
                definedName.setNameName(name);
                definedName.setRefersToFormula("Sheet1!$B$1");
            }
            for (int r = 0; r < SIZE; r++) {
                XSSFRow row = sheet.createRow(r);
                for (int c = FIRST_COLUMN; c < FIRST_COLUMN + SIZE; c++) {
                    CTCellFormula cellFormula = row.createCell(c).getCTCell().addNewF();
                    cellFormula.setT(STCellFormulaType.SHARED);
                    cellFormula.setSi(0);
                    if (r == 0 && c == FIRST_COLUMN) {
                        cellFormula.setRef("D1:F3");
                        cellFormula.setStringValue(formula);
                    }
                }
            }
            workbook.write(output);
            return output.toByteArray();
        }
    }

}
