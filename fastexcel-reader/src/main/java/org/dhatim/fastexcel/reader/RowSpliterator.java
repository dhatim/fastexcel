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

    private static final int MAX_ROWS = 1_048_576;
    private static final int MAX_COLS = 16_384;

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
        Function<String, ?> parser = getParserForType(definedType);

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
     * Copies the base formula and shifts its cell references. Everything else is kept as is, even when it looks like
     * a reference: strings, sheet names, table columns, functions such as LOG10 and defined names such as RATE2024.
     */
    private String parseSharedFormula(Integer dCol, Integer dRow, String baseFormula) {
        StringBuilder res = new StringBuilder();
        int start = 0;
        while (start < baseFormula.length()) {
            int end = findTokenEnd(baseFormula, start);
            if (isCellReference(baseFormula, start, end)) {
                res.append(shiftCell(baseFormula.substring(start, end), dCol, dRow));
            } else {
                res.append(baseFormula, start, end);
            }
            start = end;
        }
        return res.toString();
    }

    private static int findTokenEnd(String formula, int start) {
        char first = formula.charAt(start);
        int end = start + 1;
        if (first == '"' || first == '\'') {
            // String or quoted sheet name. A doubled quote inside it ends this token and starts the next one.
            end = formula.indexOf(first, end) + 1;
            return end == 0 ? formula.length() : end;
        }
        if (first == '[') {
            // Table column or workbook index. A single quote escapes the next character.
            while (end < formula.length() && formula.charAt(end) != ']') {
                end += formula.charAt(end) == '\'' ? 2 : 1;
            }
            return Math.min(end + 1, formula.length());
        }
        if (isNamePart(first)) {
            while (end < formula.length() && isNamePart(formula.charAt(end))) {
                end++;
            }
        }
        return end;
    }

    private static boolean isNamePart(char c) {
        // All operators and separators are ASCII characters
        return c > 127 || Character.isLetterOrDigit(c) || "$_.\\?".indexOf(c) >= 0;
    }

    private static boolean isCellReference(String formula, int start, int end) {
        if (end < formula.length() && (formula.charAt(end) == '(' || formula.charAt(end) == '!')) {
            return false; // function or sheet name
        }
        int pos = formula.charAt(start) == '$' ? start + 1 : start;
        int col = 0;
        for (; pos < end && col <= MAX_COLS && formula.charAt(pos) >= 'A' && formula.charAt(pos) <= 'Z'; pos++) {
            col = col * 26 + formula.charAt(pos) - 'A' + 1;
        }
        if (pos < end && formula.charAt(pos) == '$') {
            pos++;
        }
        int row = 0;
        for (; pos < end && row <= MAX_ROWS && formula.charAt(pos) >= '0' && formula.charAt(pos) <= '9'; pos++) {
            row = row * 10 + formula.charAt(pos) - '0';
        }
        // Beyond the last column or row it is a defined name, such as XFE1
        return pos == end && col > 0 && col <= MAX_COLS && row > 0 && row <= MAX_ROWS;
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
