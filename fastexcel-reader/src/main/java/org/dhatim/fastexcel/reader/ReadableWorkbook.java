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

import javax.xml.stream.XMLStreamException;
import java.io.*;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.stream.Stream;
import java.util.stream.StreamSupport;

import static org.dhatim.fastexcel.reader.DefaultXMLInputFactory.factory;

public class ReadableWorkbook implements Closeable {

    private static final String STRICT_WORKBOOK = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    private static final String STRICT_RELATIONSHIPS = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    private static final String TRANSITIONAL_RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String STRICT_MESSAGE = "Strict OOXML sheet relationships are not supported. "
            + "Save the workbook in Transitional (.xlsx) format.";

    private final OPCPackage pkg;
    private final SST sst;
    private final ReadingOptions readingOptions;

    private boolean date1904;
    private final List<Sheet> sheets = new ArrayList<>();
    private List<DefinedName> definedNames = Collections.emptyList();
    private Integer activeTab;

    public ReadableWorkbook(File inputFile) throws IOException {
        this(OPCPackage.open(inputFile), ReadingOptions.DEFAULT_READING_OPTIONS);
    }

    public ReadableWorkbook(File inputFile, ReadingOptions readingOptions) throws IOException {
        this(OPCPackage.open(inputFile, readingOptions.isWithCellFormat()), readingOptions);
    }

    /**
     * Note: will load the whole xlsx file into memory,
     * (but will not uncompress it in memory)
     */
    public ReadableWorkbook(InputStream inputStream) throws IOException {
        this(inputStream, ReadingOptions.DEFAULT_READING_OPTIONS);
    }

    /**
     * Note: will load the whole xlsx file into memory,
     * (but will not uncompress it in memory)
     */
    public ReadableWorkbook(InputStream inputStream, ReadingOptions readingOptions) throws IOException {
        this(OPCPackage.open(inputStream, readingOptions.isWithCellFormat()), readingOptions);
    }

    private ReadableWorkbook(OPCPackage pkg, ReadingOptions readingOptions) throws IOException {

        this.pkg = pkg;
        try {
            sst = SST.fromInputStream(pkg.getSharedStrings());
            try (SimpleXmlReader workbookReader = new SimpleXmlReader(factory, pkg.getWorkbookContent())) {
                readWorkbook(workbookReader);
            }
        } catch (XMLStreamException e) {
            ExcelReaderException failure = new ExcelReaderException(e);
            closeAfterFailure(failure);
            throw failure;
        } catch (IOException | RuntimeException e) {
            closeAfterFailure(e);
            throw e;
        }
        this.readingOptions = readingOptions;
    }

    private void closeAfterFailure(Exception failure) {
        try {
            pkg.close();
        } catch (IOException | RuntimeException closeFailure) {
            failure.addSuppressed(closeFailure);
        }
    }

    @Override
    public void close() throws IOException {
        pkg.close();
    }

    public boolean isDate1904() {
        return date1904;
    }

    public Stream<Sheet> getSheets() {
        return sheets.stream();
    }

    public Optional<Sheet> getSheet(int index) {
        return index < 0 || index >= sheets.size() ? Optional.empty() : Optional.of(sheets.get(index));
    }

    public Sheet getFirstSheet() {
        return sheets.get(0);
    }

    public Optional<Sheet> findSheet(String name) {
        return sheets.stream().filter(sheet -> name.equals(sheet.getName())).findFirst();
    }

    public Optional<Sheet> getActiveSheet() {
        if (activeTab == null) {
            return Optional.empty();
        }
        return getSheet(activeTab);
    }

    /**
     * Returns the workbook's defined names, including worksheet-scoped names.
     * The list is unmodifiable and follows the order of definitions in the workbook.
     *
     * @return the defined names
     */
    public List<DefinedName> getDefinedNames() {
        return definedNames;
    }

    private void readWorkbook(SimpleXmlReader r) throws XMLStreamException {
        if (!r.goTo("workbook")) {
            return;
        }
        String workbookNamespace = r.getNamespaceURI();
        while (r.nextTagIsStartElement()) {
            if (!Objects.equals(workbookNamespace, r.getNamespaceURI())) {
                r.skipElement();
                continue;
            }
            switch (r.getLocalName()) {
                case "workbookPr":
                    String date1904Value = r.getAttribute("date1904");
                    if (date1904Value != null) {
                        date1904 = "true".equalsIgnoreCase(date1904Value) || "1".equals(date1904Value);
                    }
                    r.skipElement();
                    break;
                case "bookViews":
                    r.forEach("workbookView", "bookViews", this::readWorkbookView);
                    break;
                case "sheets":
                    r.forEach("sheet", "sheets", this::createSheet);
                    break;
                case "definedNames":
                    definedNames = readDefinedNames(r, workbookNamespace);
                    break;
                default:
                    r.skipElement();
            }
        }
        // Don't reject a mixed workbook that may still have readable sheets.
        if (STRICT_WORKBOOK.equals(workbookNamespace) && !sheets.isEmpty()
                && sheets.stream().allMatch(Sheet::hasStrictRelationship)) {
            throw new ExcelReaderException(STRICT_MESSAGE);
        }
    }

    private void readWorkbookView(SimpleXmlReader r) {
        Integer viewActiveTab = r.getIntAttribute("activeTab");
        if (viewActiveTab != null) {
            activeTab = viewActiveTab;
        }
    }

    private static List<DefinedName> readDefinedNames(SimpleXmlReader r, String workbookNamespace) throws XMLStreamException {
        List<DefinedName> names = new ArrayList<>();
        while (r.nextTagIsStartElement()) {
            if (!r.isStartElement("definedName", workbookNamespace)) {
                r.skipElement();
                continue;
            }
            String name = r.getAttributeRequired("name");
            String localSheetId = r.getAttribute("localSheetId");
            Integer sheetIndex = localSheetId == null ? null : Integer.valueOf(localSheetId.trim());
            String formula = r.getValueUntilEndElement("definedName");
            names.add(new DefinedName(name, formula, sheetIndex));
        }
        return Collections.unmodifiableList(names);
    }

    private void createSheet(SimpleXmlReader r) {
        String name = r.getAttribute("name");
        String id = r.getAttribute(TRANSITIONAL_RELATIONSHIPS, "id");
        boolean strictRelationship = id == null && r.getAttribute(STRICT_RELATIONSHIPS, "id") != null;
        String stableId = r.getAttribute("sheetId");
        SheetVisibility sheetVisibility;
        if ("veryHidden".equals(r.getAttribute("state"))) {
            sheetVisibility = SheetVisibility.VERY_HIDDEN;
        } else if ("hidden".equals(r.getAttribute("state"))) {
            sheetVisibility = SheetVisibility.HIDDEN;
        } else {
            sheetVisibility = SheetVisibility.VISIBLE;
        }
        int index = sheets.size();
        sheets.add(new Sheet(this, index, id, stableId, name, sheetVisibility, strictRelationship));
    }

    Stream<Row> openStream(Sheet sheet) throws IOException {
        if (sheet.hasStrictRelationship()) {
            String name = sheet.getName() == null ? "" : " '" + sheet.getName() + "'";
            throw new ExcelReaderException("Sheet#" + sheet.getIndex() + name + ": " + STRICT_MESSAGE);
        }
        try {
            InputStream inputStream = pkg.getSheetContent(sheet);
            Stream<Row> stream = StreamSupport.stream(new RowSpliterator(this, sheet, inputStream), false);
            return stream.onClose(asUncheckedRunnable(inputStream));
        } catch (XMLStreamException e) {
            throw new IOException(e);
        }
    }

    public List<String> getFormats() {
        return pkg.getFormatList();
    }

    public Map<String, String> getNumFmtIdToFormat() {
        return pkg.getFmtIdToFmtString();
    }

    SST getSharedStringsTable() {
        return sst;
    }

    public static boolean isOOXMLZipHeader(byte[] bytes) {
        return HeaderSignatures.isHeader(bytes, HeaderSignatures.OOXML_FILE_HEADER);
    }

    public static boolean isOLE2Header(byte[] bytes) {
        return HeaderSignatures.isHeader(bytes, HeaderSignatures.OLE_2_SIGNATURE);
    }

    ReadingOptions getReadingOptions() {
        return readingOptions;
    }

    private static Runnable asUncheckedRunnable(Closeable c) {
        return () -> {
            try {
                c.close();
            } catch (IOException e) {
                throw new UncheckedIOException(e);
            }
        };
    }

}
