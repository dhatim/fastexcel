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
package org.dhatim.fastexcel;

import java.math.BigDecimal;
import java.util.*;
import java.util.stream.IntStream;

import static org.dhatim.fastexcel.CellAddress.convertNumToColString;

/**
 * Definition of a range of cells.
 */
public class Range implements Ref {

    /**
     * Worksheet where this range is defined.
     */
    private final Worksheet worksheet;
    /**
     * Top row.
     */
    private final int top;
    /**
     * Left column.
     */
    private final int left;
    /**
     * Bottom row.
     */
    private final int bottom;
    /**
     * Right column.
     */
    private final int right;

    /**
     * enable the folder scope when this range is added to a worksheet's named ranges
     */
    private boolean folderScope = false;

    /**
     * Constructor. Note coordinates are reordered if necessary to make sure
     * {@code top} &lt;= {@code bottom} and {@code left} &lt;= {@code right}.
     *
     * @param worksheet Parent worksheet.
     * @param top Top row.
     * @param left Left column.
     * @param bottom Bottom row.
     * @param right Right column.
     */
    Range(Worksheet worksheet, int top, int left, int bottom, int right) {
        this.worksheet = Objects.requireNonNull(worksheet);

        // Check limits
        if (top < 0 || top >= Worksheet.MAX_ROWS || bottom < 0 || bottom >= Worksheet.MAX_ROWS) {
            throw new IllegalArgumentException();
        }
        if (left < 0 || left >= Worksheet.MAX_COLS || right < 0 || right >= Worksheet.MAX_COLS) {
            throw new IllegalArgumentException();
        }
        this.top = Math.min(top, bottom);
        this.left = Math.min(left, right);
        this.bottom = Math.max(bottom, top);
        this.right = Math.max(right, left);
    }

    /**
     * Get parent worksheet.
     *
     * @return Parent worksheet.
     */
    public Worksheet getWorksheet() {
        return worksheet;
    }

    /**
     * Get top row.
     *
     * @return Top row.
     */
    public int getTop() {
        return top;
    }

    /**
     * Get left column.
     *
     * @return Left column.
     */
    public int getLeft() {
        return left;
    }

    /**
     * Get bottom row.
     *
     * @return Bottom row.
     */
    public int getBottom() {
        return bottom;
    }

    /**
     * Get right column.
     *
     * @return Right column.
     */
    public int getRight() {
        return right;
    }

    @Override
    public int hashCode() {
        return Objects.hash(worksheet, top, left, bottom, right);
    }

    @Override
    public boolean equals(Object obj) {
        boolean result;
        if (obj != null && obj.getClass() == this.getClass()) {
            Range other = (Range) obj;
            result = Objects.equals(worksheet, other.worksheet) && Objects.equals(top, other.top) && Objects.equals(left, other.left) && Objects.equals(bottom, other.bottom) && Objects.equals(right, other.right);
        } else {
            result = false;
        }
        return result;
    }

    @Override
    public String toString() {
        return convertNumToColString(left) + (top + 1) + ':' + convertNumToColString(right) + (bottom + 1);
    }

    /**
     * Get an absolute reference to this Range.
     *
     * ex: $A$1:$A$5
     *
     * @return absolute reference
     */
    public String toAbsoluteString() {
        return '$' + convertNumToColString(left) + '$' + (top + 1) + ":$" + convertNumToColString(right) + '$' + (bottom + 1);
    }

    /**
     * Get a new style setter for this range.
     *
     * @return Newly created style setter.
     */
    public StyleSetter style() {
        return new StyleSetter(this);
    }

    /**
     * Merge cells within this range.
     */
    public void merge() {
        worksheet.merge(this);
    }

    /**
     * Check if this range contains the given cell coordinates.
     *
     * @param r Zero-based row number.
     * @param c Zero-based column number.
     * @return {@code true} if this range contains the given cell coordinates.
     */
    public boolean contains(int r, int c) {
        return r >= top && r <= bottom && c >= left && c <= right;
    }

    /**
     * Apply shading to alternate rows in this range with the given fill
     * pattern.
     *
     * @param fill Fill pattern.
     */
    void shadeAlternateRows(Fill fill) {
        worksheet.shadeAlternateRows(this, fill);
    }

    void shadeRows(Fill fill, int eachNRows) {
        worksheet.shadeRows(this, fill, eachNRows);
    }

    /**
     * Construct a new ListDataValidation
     *
     * @param listRange The Range of the list this validation references
     * @return a new list data validation object
     */
    public ListDataValidation validateWithList(Range listRange) {
        ListDataValidation listDataValidation = new ListDataValidation(this, listRange);
        worksheet.addValidation(listDataValidation);
        return listDataValidation;
    }

    /**
     * Construct a new ListDataValidation
     *
     * @param formula The Formula to retrieve the validation list
     * @return a new list data validation object
     */
    public ListFormulaDataValidation validateWithListByFormula(String formula) {
        ListFormulaDataValidation listDataValidation = new ListFormulaDataValidation(this, new Formula(formula));
        worksheet.addValidation(listDataValidation);
        return listDataValidation;
    }

    /**
     * Construct a new ListDataValidation
     *
     * @param formula The custom validation formula
     * @return a new custom validation
     */
    public CustomDataValidation validateWithFormula(String formula) {
        CustomDataValidation customDataValidation = new CustomDataValidation(this, new Formula(formula));
        worksheet.addValidation(customDataValidation);
        return customDataValidation;
    }

    /**
     * Add a validation accepting whole numbers between two inclusive bounds.
     *
     * @param minimum Lower bound.
     * @param maximum Upper bound.
     * @return The numeric validation rule.
     * @throws IllegalArgumentException If the minimum exceeds the maximum.
     */
    public NumericDataValidation validateWithWholeNumberRange(long minimum, long maximum) {
        return addNumericValidation("whole", BigDecimal.valueOf(minimum), BigDecimal.valueOf(maximum));
    }

    /**
     * Add a validation accepting decimal numbers between two inclusive bounds.
     *
     * @param minimum Lower bound.
     * @param maximum Upper bound.
     * @return The numeric validation rule.
     * @throws IllegalArgumentException If the minimum exceeds the maximum.
     */
    public NumericDataValidation validateWithDecimalRange(BigDecimal minimum, BigDecimal maximum) {
        return addNumericValidation("decimal", minimum, maximum);
    }

    private NumericDataValidation addNumericValidation(String type, BigDecimal minimum, BigDecimal maximum) {
        NumericDataValidation validation = new NumericDataValidation(this, type, minimum, maximum);
        worksheet.addValidation(validation);
        return validation;
    }

    /**
     * Specifically define this range by assigning it a name.
     * It will be visible in the cell range dropdown menu.
     *
     * @param name string representing the name of this cell range
     */
    public void setName(String name) {
        worksheet.addNamedRange(this, name);
    }

    /**
     * Check if this range has a folder scope. It is used by {@link Worksheet#addNamedRange(Range, String)}.
     *
     * @return {@code true} if the range has a folder scope, {@code false} if it is visible only by the worksheet contains the range
     */
    public boolean isFolderScope() {
        return folderScope;
    }

    /**
     * Set the visibility of this range
     *
     * @param folderScope {@code true} to allow to see the range by all worksheet
     */
    public void setFolderScope(boolean folderScope) {
        this.folderScope = folderScope;
    }

    /**
     * Return the set of styles used by the cells in this range.
     *
     * @return Set of styles.
     */
    Set<Integer> getStyles() {
        Set<Integer> result = new HashSet<>();
        for (int r = top; r <= bottom; ++r) {
            for (int c = left; c <= right; ++c) {
                result.add(getWorksheet().cell(r, c).getStyle());
            }
        }
        return result;
    }

    /**
     * Apply new (merged) styles to the cells in this range.
     *
     * @param styles Map giving new style for each old style.
     */
    void applyStyle(Map<Integer, Integer> styles) {
        for (int r = top; r <= bottom; ++r) {
            for (int c = left; c <= right; ++c) {
                Cell cell = getWorksheet().cell(r, c);
                cell.setStyle(styles.get(cell.getStyle()));
            }
        }
    }
    public void setHyperlink(HyperLink hyperLink){
        this.worksheet.value(top,left,hyperLink.getDisplayStr());
        this.worksheet.addHyperlink(this,hyperLink);
    }

    public Table createTable() {
        int columnCount = this.right - this.left + 1;
        String[] headers = IntStream.rangeClosed(1, columnCount).mapToObj(i -> "Column" + i).toArray(String[]::new);
        return createTable(headers);
    }

    public Table createTable(String... headers) {
        return worksheet.addTable(this, headers);
    }
}
