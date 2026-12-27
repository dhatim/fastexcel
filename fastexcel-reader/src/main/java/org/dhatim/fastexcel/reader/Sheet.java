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

import java.io.IOException;
import java.util.List;
import java.util.stream.Collectors;
import java.util.stream.Stream;

public class Sheet {

    private final ReadableWorkbook workbook;
    private final int index;
    private final String id;
    private final boolean strictRelationship;
    private final String stableId;
    private final String name;
    private final SheetVisibility visibility;
    private List<CellRangeAddress> mergedCells;

    Sheet(ReadableWorkbook workbook, int index, String id, String stableId,
          String name, SheetVisibility visibility, boolean strictRelationship) {
        this.workbook = workbook;
        this.index = index;
        this.id = id;
        this.strictRelationship = strictRelationship;
        this.stableId = stableId;
        this.name = name;
        this.visibility = visibility;
    }

    public int getIndex() {
        return index;
    }

    public String getId() {
        return id;
    }

    boolean hasStrictRelationship() {
        return strictRelationship;
    }

    public String getStableId() {
        return stableId;
    }

    public String getName() {
        return name;
    }

    public SheetVisibility getVisibility() {
        return visibility;
    }

    public Stream<Row> openStream() throws IOException {
        return workbook.openStream(this);
    }

    public List<Row> read() throws IOException {
        try (Stream<Row> stream = openStream()) {
            return stream.collect(Collectors.toList());
        }
    }

    /**
     * Returns the merged cell ranges of this sheet.
     * <p>
     * Available once the rows have been read to the end, using {@link #read()} or a stream from {@link #openStream()}.
     *
     * @throws IllegalStateException if the rows have not been read to the end
     */
    public List<CellRangeAddress> getMergedCells() {
        if (mergedCells == null) {
            throw new IllegalStateException("Merged cells are available once the rows of sheet " + name + " have been read");
        }
        return mergedCells;
    }

    void setMergedCells(List<CellRangeAddress> mergedCells) {
        this.mergedCells = mergedCells;
    }

}
