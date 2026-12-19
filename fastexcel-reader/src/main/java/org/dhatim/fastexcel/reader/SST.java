package org.dhatim.fastexcel.reader;


import javax.xml.stream.XMLStreamException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;

import static org.dhatim.fastexcel.reader.DefaultXMLInputFactory.factory;

class SST {
  private static final SST EMPTY = new SST();
  private final SimpleXmlReader reader;
  private final List<String> values = new ArrayList<>();

  private SST() {
    reader = null;
  }

  SST(InputStream in) throws XMLStreamException {
    reader = new SimpleXmlReader(factory, in);
  }

  static SST fromInputStream(InputStream in) throws XMLStreamException {
    return in == null ? EMPTY : new SST(in);
  }

  String getItemAt(int index) throws XMLStreamException {
    if (index < 0) {
      throw new ExcelReaderException("Invalid shared string index: " + index);
    }
    if (reader == null) {
      return null;
    }
    readUpTo(index);
    return values.get(index);
  }

    private void readUpTo(int index) throws XMLStreamException {
        while (index >= values.size()) {
            if (!reader.goTo("si")) {
                throw new ExcelReaderException("Shared string index " + index
                        + " exceeds shared string table size " + values.size());
            }
            values.add(readStringItem(reader));
        }
    }

    // Shared strings (si) and inline strings (is) use the same rich text structure.
    static String readStringItem(SimpleXmlReader reader) throws XMLStreamException {
        String endElement = reader.getLocalName();
        StringBuilder sb = new StringBuilder();
        while (reader.goTo(() -> reader.isStartElement("t")
                || reader.isStartElement("rPh")
                || reader.isEndElement(endElement))) {
            if (reader.isEndElement(endElement)) {
                break;
            }
            if (reader.isStartElement("rPh")) {
                reader.skipElement();
            } else {
                sb.append(reader.getValueUntilEndElement("t"));
            }
        }
        return sb.toString();
    }
}
