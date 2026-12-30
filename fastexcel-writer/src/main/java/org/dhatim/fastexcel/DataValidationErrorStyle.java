package org.dhatim.fastexcel;

import java.util.Locale;

/**
 * @author rjewing
 */
public enum DataValidationErrorStyle {
    STOP, WARNING, INFORMATION;

    @Override
    public String toString() {
        return this.name().toLowerCase(Locale.ROOT);
    }
}
