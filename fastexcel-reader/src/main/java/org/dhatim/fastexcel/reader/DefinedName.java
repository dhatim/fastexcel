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

import java.util.OptionalInt;

/**
 * A name for a reference, formula, or constant in an Excel workbook.
 */
public final class DefinedName {

    private final String name;
    private final String formula;
    private final Integer localSheetIndex;

    DefinedName(String name, String formula, Integer localSheetIndex) {
        this.name = name;
        this.formula = formula;
        this.localSheetIndex = localSheetIndex;
    }

    public String getName() {
        return name;
    }

    /**
     * Returns the reference, formula, or constant text as stored in the workbook.
     *
     * @return the definition text
     */
    public String getFormula() {
        return formula;
    }

    /**
     * Returns the zero-based index of the worksheet that owns a local name.
     * Use it with {@link ReadableWorkbook#getSheet(int)}.
     *
     * @return the worksheet index, or an empty value for workbook-scoped names
     */
    public OptionalInt getLocalSheetIndex() {
        return localSheetIndex == null ? OptionalInt.empty() : OptionalInt.of(localSheetIndex);
    }
}
