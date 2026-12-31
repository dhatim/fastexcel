package org.dhatim.fastexcel;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.util.Date;

import static org.junit.jupiter.api.Assertions.assertEquals;

class JdbcDateTest {

    @Test
    void writesSqlDate() throws IOException {
        LocalDate date = LocalDate.of(2024, 2, 29);
        assertEquals(date.atStartOfDay(), roundTrip(java.sql.Date.valueOf(date)));
    }

    @Test
    void writesSqlTime() throws IOException {
        LocalTime time = LocalTime.of(12, 34, 56);
        assertEquals(time, roundTrip(java.sql.Time.valueOf(time)).toLocalTime());
    }

    private LocalDateTime roundTrip(Date value) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try (Workbook wb = new Workbook(out, "Test", "1.0")) {
            wb.newWorksheet("Orders").value(0, 0, value);
        }
        try (XSSFWorkbook wb = new XSSFWorkbook(new ByteArrayInputStream(out.toByteArray()))) {
            return wb.getSheetAt(0).getRow(0).getCell(0).getLocalDateTimeCellValue();
        }
    }
}
