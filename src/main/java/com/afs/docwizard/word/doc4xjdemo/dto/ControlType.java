package com.afs.docwizard.word.doc4xjdemo.dto;

import jakarta.xml.bind.JAXBElement;
import lombok.RequiredArgsConstructor;
import org.docx4j.XmlUtils;
import org.docx4j.wml.*;


@RequiredArgsConstructor
public enum ControlType {
  RICH_TEXT,
  PLAIN_TEXT,
  DATE,
  PICTURE,
  COMBO_BOX,
  DROP_DOWN_LIST,
  CHECKBOX,
  REPEATING_SECTION,
  UNKNOWN;

  private static ControlType detectType(SdtPr pr) {
    if (pr == null) return ControlType.UNKNOWN;

    for (Object o : pr.getRPrOrAliasOrLock()) {
      // If it's a JAXBElement, use its element name
      if (o instanceof JAXBElement<?> el) {
        String local = el.getName().getLocalPart();
        // Most SDT kinds appear as these element names
        switch (local) {
          case "text":                return ControlType.PLAIN_TEXT;       // <w:text/>
          case "date":                return ControlType.DATE;             // <w:date/>
          case "comboBox":            return ControlType.COMBO_BOX;        // <w:comboBox/>
          case "dropDownList":        return ControlType.DROP_DOWN_LIST;   // <w:dropDownList/>
          case "checkbox":            return ControlType.CHECKBOX;         // <w:checkbox/>
          case "picture":             return ControlType.PICTURE;          // <w:picture/>
          case "repeatingSection":
          case "repeatingSectionItem":return ControlType.REPEATING_SECTION;// w14/w15 repeating
          case "richText":            return ControlType.RICH_TEXT;        // <w:richText/>
          default: /* keep looking */ break;
        }
      }

      // Otherwise unwrap and match inner classes when available
      Object u = XmlUtils.unwrap(o);
      if (u instanceof SdtPr.Picture)  return ControlType.PICTURE;
      if (u instanceof SdtPr.RichText) return ControlType.RICH_TEXT;
      // You may also see SdtPr.Alias/Tag/etc., which aren't type indicators.
    }

    // If nothing explicit is set, treat as Rich Text (default behavior in Word)
    return ControlType.RICH_TEXT;
  }
}