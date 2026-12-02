package org.dhatim.fastexcel;

import java.io.IOException;

interface DataValidation {

    /**
     * Write this dataValidation as an XML element.
     *
     * @param w Output writer.
     * @throws IOException If an I/O error occurs.
     */
    void write(Writer w) throws IOException;

    static void writePromptAttributes(Writer w, Boolean showInputMessage, String promptTitle, String prompt)
            throws IOException {
        if (showInputMessage != null) {
            w.append(" showInputMessage=\"").append(showInputMessage.toString()).append('"');
        }
        if (promptTitle != null) {
            w.append(" promptTitle=\"").appendEscaped(promptTitle).append('"');
        }
        if (prompt != null) {
            w.append(" prompt=\"").appendEscaped(prompt).append('"');
        }
    }
}
