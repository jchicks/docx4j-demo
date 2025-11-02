package com.afs.docwizard.word.doc4xjdemo.util;

import com.afs.docwizard.word.doc4xjdemo.dto.SdtInfo;
import jakarta.xml.bind.JAXBElement;
import lombok.extern.slf4j.Slf4j;
import org.docx4j.TraversalUtil;
import org.docx4j.XmlUtils;
import org.docx4j.finders.SdtFinder;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.Part;
import org.docx4j.openpackaging.parts.WordprocessingML.MainDocumentPart;
import org.docx4j.wml.ContentAccessor;
import org.docx4j.wml.SdtElement;
import org.docx4j.wml.SdtPr;
import org.docx4j.wml.Text;

import java.util.ArrayList;
import java.util.LinkedList;
import java.util.List;
import java.util.Queue;
import java.util.stream.Collectors;

@Slf4j
public class DocxUtil {

  private DocxUtil(){}

  public static List<SdtInfo> listAllContentControls(WordprocessingMLPackage wordprocessingMLPackage) {
    // Collect SDTs from all relevant parts
    List<SdtElement> allSdts = new ArrayList<>();
    for (Part p : wordprocessingMLPackage.getParts().getParts().values()) {
      if (p instanceof MainDocumentPart mdp) {
        allSdts.addAll(findSdts(mdp.getContent()));
      } else if (p instanceof ContentAccessor ca) {
        allSdts.addAll(findSdts(ca.getContent()));
      }
    }

    log.debug("Found {} content controls", allSdts.size());

    List<SdtInfo> out = new ArrayList<>(allSdts.size());
    for (SdtElement sdt : allSdts) {
      SdtPr pr = sdt.getSdtPr();

      Long id    = (pr != null && pr.getId() != null) ? pr.getId().getVal().longValue() : null;
      String alias = readAlias(pr);   // <- fixed
      String tag   = readTag(pr);     // <- safer
      String text  = extractPlainText(sdt);

      out.add(new SdtInfo(id, alias, tag, text));
    }
    return out;
  }

  public static List<SdtElement> findSdts(List<Object> contentTree) {
    SdtFinder finder = new SdtFinder();
    new TraversalUtil(contentTree, finder);
    return finder.getSdtList();
  }

  public static String readAlias(SdtPr pr) {
    if (pr == null) return "";
    // Fast path: docx4j exposes a convenience finder
    Object obj = pr.getByClass(org.docx4j.wml.SdtPr.Alias.class);
    if (obj instanceof org.docx4j.wml.SdtPr.Alias a && a.getVal() != null) {
      return a.getVal();
    }
    // Fallback: scan for JAXBElement with localPart="alias"
    for (Object o : pr.getRPrOrAliasOrLock()) {
      if (o instanceof jakarta.xml.bind.JAXBElement<?> el &&
        "alias".equals(el.getName().getLocalPart()) &&
        el.getValue() instanceof org.docx4j.wml.SdtPr.Alias a &&
        a.getVal() != null)
      {
        return a.getVal();
      }
    }
    return "";
  }

  public static String extractPlainText(Object node) {
//    List<Text> texts = new ArrayList<>();
//    collectTexts(node, texts);

    List<Text> texts = collectTextsNonRecursive(node);

    return texts
      .stream()
      .map(Text::getValue)
      .collect(Collectors.joining(" "))
      .replaceAll("\\s+", " ")
      .trim();
  }

  public static void collectTexts(Object o, List<Text> out) {
    Object u = XmlUtils.unwrap(o);
    if (u instanceof Text t) {
      out.add(t);
      return;
    }
    if (u instanceof ContentAccessor ca) {
      for (Object child : ca.getContent()) {
        collectTexts(child, out);
      }
    } else if (u instanceof JAXBElement<?> jaxb) {
      collectTexts(jaxb.getValue(), out);
    }
  }

  public static List<Text> collectTextsNonRecursive(Object root) {
    List<Text> textList = new ArrayList<>();
    Object node = XmlUtils.unwrap(root);

    Queue<Object> queue = new LinkedList<>();
    queue.add(node);

    while(!queue.isEmpty()) {
      var curr = XmlUtils.unwrap(queue.poll());

      if (curr instanceof Text text) {
        textList.add(text);
      }
      else if (curr instanceof ContentAccessor contentAccessor) {
        queue.addAll(contentAccessor.getContent());
      }
      else if (curr instanceof JAXBElement<?> jaxb) {
        queue.add(jaxb.getValue());
      }
    }

    return textList;
  }

  public static String readTag(SdtPr pr) {
    if (pr == null || pr.getTag() == null || pr.getTag().getVal() == null) return "";
    return pr.getTag().getVal();
  }
}
