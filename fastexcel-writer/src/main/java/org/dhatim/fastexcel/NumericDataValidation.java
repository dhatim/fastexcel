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

import java.io.IOException;
import java.math.BigDecimal;
import java.util.Objects;

/** A whole-number or decimal validation with inclusive bounds. */
public class NumericDataValidation implements DataValidation {
    private final Range range;
    private final String type;
    private final BigDecimal minimum;
    private final BigDecimal maximum;
    private boolean allowBlank = true;
    private boolean showErrorMessage;
    private DataValidationErrorStyle errorStyle = DataValidationErrorStyle.INFORMATION;

    NumericDataValidation(Range range, String type, BigDecimal minimum, BigDecimal maximum) {
        this.range = range;
        this.type = type;
        this.minimum = Objects.requireNonNull(minimum, "minimum");
        this.maximum = Objects.requireNonNull(maximum, "maximum");
        if (minimum.compareTo(maximum) > 0) {
            throw new IllegalArgumentException("minimum must not exceed maximum");
        }
    }

    /**
     * Configure whether blank cells pass validation.
     *
     * @param allowBlank Whether to accept blank cells.
     * @return This validation rule.
     */
    public NumericDataValidation allowBlank(boolean allowBlank) {
        this.allowBlank = allowBlank;
        return this;
    }

    /**
     * Configure whether Excel shows its error alert for invalid values.
     *
     * @param showErrorMessage Whether to show the alert.
     * @return This validation rule.
     */
    public NumericDataValidation showErrorMessage(boolean showErrorMessage) {
        this.showErrorMessage = showErrorMessage;
        return this;
    }

    /**
     * Set the style of the validation alert.
     *
     * @param errorStyle Alert style.
     * @return This validation rule.
     */
    public NumericDataValidation errorStyle(DataValidationErrorStyle errorStyle) {
        this.errorStyle = Objects.requireNonNull(errorStyle, "errorStyle");
        return this;
    }

    @Override
    public void write(Writer w) throws IOException {
        w.append("<dataValidation sqref=\"")
                .append(range.toString())
                .append("\" type=\"")
                .append(type)
                .append("\" operator=\"between\" allowBlank=\"")
                .append(String.valueOf(allowBlank))
                .append("\" errorStyle=\"")
                .append(errorStyle.toString())
                .append("\" showErrorMessage=\"")
                .append(String.valueOf(showErrorMessage))
                .append("\"><formula1>")
                .append(minimum.toString())
                .append("</formula1><formula2>")
                .append(maximum.toString())
                .append("</formula2></dataValidation>");
    }
}
