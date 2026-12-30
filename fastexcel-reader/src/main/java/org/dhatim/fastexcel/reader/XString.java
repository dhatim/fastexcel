package org.dhatim.fastexcel.reader;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Cell strings are of the OOXML type ST_Xstring, where "_xHHHH_" stands for the
 * character with that code. Excel writes a carriage return as "_x000D_" for example,
 * and a literal underscore starting such a sequence as "_x005F_".
 */
final class XString {

    private static final Pattern ESCAPE = Pattern.compile("_x([0-9a-fA-F]{4})_");

    private XString() {
    }

    static String decode(String s) {
        if (!s.contains("_x")) {
            return s;
        }
        Matcher matcher = ESCAPE.matcher(s);
        StringBuilder sb = new StringBuilder(s.length());
        int end = 0;
        while (matcher.find()) {
            sb.append(s, end, matcher.start()).append((char) Integer.parseInt(matcher.group(1), 16));
            end = matcher.end();
        }
        return sb.append(s, end, s.length()).toString();
    }
}
