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

import static org.dhatim.fastexcel.reader.DefaultXMLInputFactory.factory;

import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.time.temporal.ChronoUnit;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.Iterator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.NoSuchElementException;
import java.util.Optional;
import java.util.Spliterator;
import java.util.function.Consumer;
import java.util.function.Function;

import javax.xml.stream.XMLStreamException;

class RowSpliterator implements Spliterator<Row> {

    private final SimpleXmlReader r;
    private final ReadableWorkbook workbook;
    private final Sheet sheet;

    private final HashMap<Integer, BaseFormulaCell> sharedFormula = new HashMap<>();
    private final HashMap<CellRangeAddress, String> arrayFormula = new HashMap<>();
    // Array formula ranges that may cover the current row or the rows below it. Rows are normally read in
    // ascending order, so a range is dropped from here once the reader has moved past its last row.
    private final LinkedHashMap<CellRangeAddress, String> activeArrayFormula = new LinkedHashMap<>();
    private int arrayFormulaRow = -1;
    private int rowCapacity = 16;
    private int trackedRowIndex = 0;

    public RowSpliterator(ReadableWorkbook workbook, Sheet sheet, InputStream inputStream) throws XMLStreamException {
        this.workbook = workbook;
        this.sheet = sheet;
        this.r = new SimpleXmlReader(factory, inputStream);

        r.goTo("sheetData");
    }

    public RowSpliterator(ReadableWorkbook workbook, InputStream inputStream) throws XMLStreamException {
        this(workbook, null, inputStream);
    }

    @Override
    public boolean tryAdvance(Consumer<? super Row> action) {
        try {
            if (hasNext()) {
                action.accept(next());
                return true;
            } else {
                return false;
            }
        } catch (XMLStreamException e) {
            throw new ExcelReaderException(e);
        }
    }

    @Override
    public Spliterator<Row> trySplit() {
        return null;
    }

    @Override
    public long estimateSize() {
        return Long.MAX_VALUE;
    }

    @Override
    public int characteristics() {
        return DISTINCT | IMMUTABLE | NONNULL | ORDERED;
    }

    private boolean hasNext() throws XMLStreamException {
        if (r.goTo(() -> r.isStartElement("row") || r.isEndElement("sheetData"))) {
            if ("row".equals(r.getLocalName())) {
                return true;
            }
            // mergeCells follows sheetData: read the merged cell ranges in the same pass, after the last row
            if (sheet != null) {
                sheet.setMergedCells(readMergedCells());
            }
            return false;
        } else {
            return false;
        }
    }

    private List<CellRangeAddress> readMergedCells() throws XMLStreamException {
        List<CellRangeAddress> mergedCells = new ArrayList<>();
        r.forEach("mergeCell", "mergeCells", reader -> mergedCells.add(CellRangeAddress.valueOf(reader.getAttribute("ref"))));
        return Collections.unmodifiableList(mergedCells);
    }


    private Row next() throws XMLStreamException {
        if (!"row".equals(r.getLocalName())) {
            throw new NoSuchElementException();
        }

        int trackedColIndex = 0;
        int rowIndex = getRowIndexWithFallback(trackedRowIndex);
        String hiddenAttribute = r.getAttribute("hidden");
        boolean isHidden = "1".equals(hiddenAttribute) || "true".equals(hiddenAttribute);

        List<Cell> cells = new ArrayList<>(rowCapacity);
        int physicalCellCount = 0;

        while (r.goTo(() -> r.isStartElement("c") || r.isEndElement("row"))) {
            if ("row".equals(r.getLocalName())) {
                break;
            }

            Cell cell = parseCell(trackedColIndex++);
            CellAddress addr = cell.getAddress();
            // we may have to adjust because we may have skipped blanks
            trackedColIndex = addr.getColumn() + 1;
            ensureSize(cells, addr.getColumn() + 1);

            cells.set(addr.getColumn(), cell);
            physicalCellCount++;
        }
        trackedRowIndex++;
        rowCapacity = Math.max(rowCapacity, cells.size());
        return new Row(rowIndex, physicalCellCount, cells, isHidden);
    }

    private int getRowIndexWithFallback(int fallbackRowIndex) {
        Integer rowIndexOrNull = r.getIntAttribute("r");
        return rowIndexOrNull != null ? rowIndexOrNull : fallbackRowIndex;
    }

    private CellAddress getCellAddressWithFallback(int trackedColIndex, int trackedRowIndex) {
        String cellRefOrNull = r.getAttribute("r");
        return cellRefOrNull != null ?
                new CellAddress(cellRefOrNull) :
                new CellAddress(trackedRowIndex, trackedColIndex);
    }

    private Cell parseCell(int trackedColIndex) throws XMLStreamException {
        CellAddress addr = getCellAddressWithFallback(trackedColIndex, trackedRowIndex);
        String type = r.getOptionalAttribute("t").orElse("n");
        String styleString = r.getAttribute("s");
        String formatId = null;
        String formatString = null;
        if (styleString != null) {
            int index = Integer.parseInt(styleString);
            if (index < workbook.getFormats().size()) {
                formatId = workbook.getFormats().get(index);
                formatString = workbook.getNumFmtIdToFormat().get(formatId);
            }
        }

        if ("inlineStr".equals(type)) {
            return parseInlineStr(addr);
        } else if ("s".equals(type)) {
            return parseString(addr);
        } else {
            return parseOther(addr, type, formatId, formatString);
        }
    }

    private Cell parseOther(CellAddress addr, String type, String dataFormatId, String dataFormatString)
            throws XMLStreamException {
        CellType definedType = parseType(type);
        Function<String, ?> parser = "d".equals(type) ? this::parseIsoDate : getParserForType(definedType);

        Object value = null;
        String formula = null;
        String rawValue = null;
        while (r.goTo(() -> r.isStartElement("v") || r.isEndElement("c") || r.isStartElement("f"))) {
            if ("v".equals(r.getLocalName())) {
                rawValue = r.getValueUntilEndElement("v");
                try {
                    value = "".equals(rawValue) ? null : parser.apply(rawValue);
                } catch (ExcelReaderException e) {
                    if (workbook.getReadingOptions().isCellInErrorIfParseError()) {
                        value = null;
                        definedType = CellType.ERROR;
                    } else {
                        throw e;
                    }
                }
            } else if ("f".equals(r.getLocalName())) {
                String ref = r.getAttribute("ref");
                String t = r.getAttribute("t");
                String si = r.getAttribute("si");
                Integer siInt = si == null ? null : Integer.parseInt(si);
                formula = r.getValueUntilEndElement("f");
                if ("array".equals(t) && ref != null) {
                    CellRangeAddress range = CellRangeAddress.valueOf(ref);
                    arrayFormula.put(range, formula);
                    activeArrayFormula.put(range, formula);
                }
                if ("shared".equals(t)) {
                    if (ref != null) {
                        CellRangeAddress range = CellRangeAddress.valueOf(ref);
                        sharedFormula.put(siInt, new BaseFormulaCell(addr, formula, range));
                    } else {
                        formula = parseSharedFormula(siInt, addr);
                    }
                }
            } else {
                break;
            }
        }

        if (formula == null || "".equals(formula)) {
            formula = getArrayFormula(addr).orElse(null);
        }

        if (formula == null && value == null && definedType == CellType.NUMBER) {
            return new Cell(workbook, CellType.EMPTY, null, addr, null, rawValue);
        } else {
            CellType cellType = formula != null ? CellType.FORMULA : definedType;
            return new Cell(workbook, cellType, value, addr, formula, rawValue, dataFormatId, dataFormatString);
        }
    }

    private String parseSharedFormula(Integer si, CellAddress addr) {
        BaseFormulaCell baseFormulaCell = sharedFormula.get(si);
        if (baseFormulaCell == null) {
            throw new ExcelReaderException("Missing base formula for shared formula index " + si + " at " + addr);
        }
        int dRow = addr.getRow() - baseFormulaCell.getBaseCelAddr().getRow();
        int dCol = addr.getColumn() - baseFormulaCell.getBaseCelAddr().getColumn();
        String baseFormula = baseFormulaCell.getFormula();
        return parseSharedFormula(dCol, dRow, baseFormula);
    }

    /**
     * @see <a href="https://github.com/qax-os/excelize/blob/master/cell.go">here</a>
     */
    private String parseSharedFormula(Integer dCol, Integer dRow, String baseFormula) {
        StringBuilder res = new StringBuilder();
        int start = 0;
        boolean stringLiteral = false;
        for (int end = 0; end < baseFormula.length(); end++) {
            char c = baseFormula.charAt(end);
            if ('"' == c) {
                stringLiteral = !stringLiteral;
            }
            if (stringLiteral) {
                continue;// Skip characters in quotes
            }
            if (c >= 'A' && c <= 'Z' || c == '$') {

                res.append(baseFormula.substring(start, end));
                start = end;
                end++;
                boolean foundNum = false;
                for (; end < baseFormula.length(); end++) {
                    char idc = baseFormula.charAt(end);
                    if (idc >= '0' && idc <= '9' || idc == '$') {
                        foundNum = true;
                    } else if (idc >= 'A' && idc <= 'Z') {
                        if (foundNum) {
                            break;
                        }
                    } else {
                        break;
                    }
                }
                if (foundNum) {
                    String cellID = baseFormula.substring(start, end);
                    res.append(shiftCell(cellID, dCol, dRow));
                    start = end;
                }
            }
        }

        if (start < baseFormula.length()) {
            res.append(baseFormula.substring(start));
        }

        return res.toString();
    }

    /**
     * @see <a href="https://github.com/qax-os/excelize/blob/master/cell.go">here</a>
     */
    private String shiftCell(String cellID, Integer dCol, Integer dRow) {
        CellAddress cellAddress = new CellAddress(cellID);
        int fCol = cellAddress.getColumn();
        int fRow = cellAddress.getRow();

        String signCol = "", signRow = "";
        if (cellID.indexOf("$") == 0) {
            signCol = "$";
        } else {
            // Shift column
            fCol += dCol;
        }
        if (cellID.lastIndexOf("$") > 0) {
            signRow = "$";
        } else {
            // Shift row
            fRow += dRow;
        }
        String colName = CellAddress.convertNumToColString(fCol);
        return signCol + colName + signRow + (++fRow);
    }


    private Cell parseString(CellAddress addr) throws XMLStreamException {
        r.goTo(() -> r.isStartElement("v") || r.isEndElement("c"));
        if (r.isEndElement("c")) {
            return empty(addr, CellType.STRING);
        }
        String v = r.getValueUntilEndElement("v");
        if (v.isEmpty()) {
            return empty(addr, CellType.STRING);
        }
        int index = Integer.parseInt(v);
        String sharedStringValue = workbook.getSharedStringsTable().getItemAt(index);
        Object value = sharedStringValue;
        String formula = null;
        String rawValue = sharedStringValue;
        return new Cell(workbook, CellType.STRING, value, addr, formula, rawValue);
    }

    private Cell empty(CellAddress addr, CellType type) {
        return new Cell(workbook, type, "", addr, null, "");
    }

    private Cell parseInlineStr(CellAddress addr) throws XMLStreamException {
        Object value = null;
        String formula = null;
        String rawValue = null;
        while (r.goTo(() -> r.isStartElement("is") || r.isEndElement("c") || r.isStartElement("f"))) {
            if ("is".equals(r.getLocalName())) {
                rawValue = r.getValueUntilEndElement("is");
                value = rawValue;
            } else if ("f".equals(r.getLocalName())) {
                formula = r.getValueUntilEndElement("f");
            } else {
                break;
            }
        }
        CellType cellType = formula == null ? CellType.STRING : CellType.FORMULA;
        return new Cell(workbook, cellType, value, addr, formula, rawValue);
    }

    private Optional<String> getArrayFormula(CellAddress addr) {
        int row = addr.getRow();
        if (row < arrayFormulaRow) {
            // rows out of order: ranges already dropped may cover this row, so look at all of them
            return findArrayFormula(arrayFormula, addr);
        }
        if (row > arrayFormulaRow) {
            for (Iterator<CellRangeAddress> it = activeArrayFormula.keySet().iterator(); it.hasNext(); ) {
                if (it.next().getLastRow() < row) {
                    it.remove();
                }
            }
            arrayFormulaRow = row;
        }
        return findArrayFormula(activeArrayFormula, addr);
    }

    private static Optional<String> findArrayFormula(Map<CellRangeAddress, String> ranges, CellAddress addr) {
        for (Map.Entry<CellRangeAddress, String> entry : ranges.entrySet()) {
            if (entry.getKey().isInRange(addr.getRow(), addr.getColumn())) {
                return Optional.of(entry.getValue());
            }
        }
        return Optional.empty();
    }

    private CellType parseType(String type) {
        switch (type) {
            case "b":
                return CellType.BOOLEAN;
            case "e":
                return CellType.ERROR;
            case "n":
            case "d":
                return CellType.NUMBER;
            case "str":
                return CellType.FORMULA;
            case "s":
            case "inlineStr":
                return CellType.STRING;
        }
        throw new IllegalStateException("Unknown cell type : " + type);
    }

    private Function<String, ?> getParserForType(CellType type) {
        switch (type) {
            case BOOLEAN:
                return RowSpliterator::parseBoolean;
            case NUMBER:
                return RowSpliterator::parseNumber;
            case FORMULA:
            case ERROR:
                return Function.identity();
        }
        throw new IllegalStateException("No parser defined for type " + type);
    }

    private static BigDecimal parseNumber(String s) {
        try {
            return new BigDecimal(s);
        } catch (NumberFormatException e) {
            throw new ExcelReaderException("Cannot parse number : " + s, e);
        }
    }

    /**
     * Converts the ISO 8601 value of a date cell to the serial number that a numeric date cell holds.
     */
    private BigDecimal parseIsoDate(String s) {
        LocalDate date = null;
        LocalTime time = LocalTime.MIDNIGHT;
        try {
            if (s.indexOf('T') >= 0) {
                LocalDateTime dateTime = LocalDateTime.parse(s, DateTimeFormatter.ISO_DATE_TIME);
                date = dateTime.toLocalDate();
                time = dateTime.toLocalTime();
            } else if (s.indexOf(':') >= 0) {
                time = LocalTime.parse(s, DateTimeFormatter.ISO_TIME);
            } else {
                date = LocalDate.parse(s, DateTimeFormatter.ISO_DATE);
            }
        } catch (DateTimeParseException e) {
            throw new ExcelReaderException("Cannot parse date : " + s, e);
        }

        long days = 0;
        if (date != null) {
            LocalDate epoch;
            if (workbook.isDate1904()) {
                epoch = LocalDate.of(1904, 1, 1);
            } else if (date.isBefore(LocalDate.of(1900, 3, 1))) {
                epoch = LocalDate.of(1899, 12, 31);
            } else {
                // Excel counts 2/29/1900, which does not exist
                epoch = LocalDate.of(1899, 12, 30);
            }
            days = ChronoUnit.DAYS.between(epoch, date);
        }

        BigDecimal serial = BigDecimal.valueOf(days);
        if (time.equals(LocalTime.MIDNIGHT)) {
            return serial;
        }
        return serial.add(BigDecimal.valueOf(time.toNanoOfDay())
                .divide(BigDecimal.valueOf(ChronoUnit.DAYS.getDuration().toNanos()), 15, RoundingMode.HALF_UP));
    }

    private static Boolean parseBoolean(String s) {
        if ("0".equals(s)) {
            return Boolean.FALSE;
        } else if ("1".equals(s)) {
            return Boolean.TRUE;
        } else {
            throw new ExcelReaderException("Invalid boolean cell value: '" + s + "'. Expecting '0' or '1'.");
        }
    }

    private static void ensureSize(List<?> list, int newSize) {
        if (list.size() == newSize) {
            return;
        }
        int toAdd = newSize - list.size();
        for (int i = 0; i < toAdd; i++) {
            list.add(null);
        }
    }

}
