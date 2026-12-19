package org.dhatim.fastexcel.reader;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.ByteArrayInputStream;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;

import org.junit.jupiter.api.Test;

public class RowSpliteratorTest {

	@Test
	void testBlankCells() throws Exception {
		InputStream is = Resources.open("/xml/blank_cells.xml");
		RowSpliterator it = new RowSpliterator(null, null, is);
		it.tryAdvance(row -> {
			assertEquals(1, row.getRowNum());
			assertEquals(8, row.getCellCount());
			Cell cell = row.getCell(7);
			assertEquals("H1", cell.getAddress().toString());
		});
		it.tryAdvance(row -> {
			assertEquals(8, row.getCellCount());
			Cell cell = row.getCell(7);
			assertEquals("H2", cell.getAddress().toString());
		});
	}

	@Test
	void missingReferencesFollowTheSheetRowNumber() throws Exception {
		String xml = "<sheetData>"
				+ "<row r=\"5\"><c r=\"C5\"><v>3</v></c><c><v>4</v></c></row>"
				+ "<row><c><v>6</v></c></row></sheetData>";
		InputStream is = new ByteArrayInputStream(xml.getBytes(StandardCharsets.UTF_8));
		RowSpliterator it = new RowSpliterator(null, null, is);
		List<Row> rows = new ArrayList<>();
		it.forEachRemaining(rows::add);
		assertEquals(2, rows.size());
		Row first = rows.get(0);
		Cell cell = first.getCell(3);
		assertEquals("D5", cell.getAddress().toString());
		assertEquals(cell, first.getCell(cell.getAddress()));
		assertEquals(6, rows.get(1).getRowNum());
		assertEquals("A6", rows.get(1).getCell(0).getAddress().toString());
	}
}
