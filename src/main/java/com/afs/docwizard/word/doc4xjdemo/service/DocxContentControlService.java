package com.afs.docwizard.word.doc4xjdemo.service;

import com.afs.docwizard.word.doc4xjdemo.dto.SdtInfo;
import lombok.Getter;
import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.springframework.beans.factory.annotation.Value;
import jakarta.xml.bind.JAXBElement;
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
import org.docx4j.wml.R;

import org.springframework.core.io.Resource;
import org.springframework.stereotype.Service;

import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;


@Slf4j
@Service
@RequiredArgsConstructor
public class DocxContentControlService {

  @Getter
  @Value("classpath:templates/PWS_Editable_Form_Blank_No_Overall_Doc_Cntrl3.docx")
  private Resource templateResource;

  public void retrieveTemplate() {
    try (InputStream in = templateResource.getInputStream()) {
      var pkg = WordprocessingMLPackage.load(in);
      var controls = listAllContentControls(pkg);

      updateTextForContentControl(controls, pkg);

      log.info("processed controls successfully.");
    }
    catch (Exception e) {
      log.error("Failed to read content controls from {}", templateResource, e);
      throw new IllegalStateException("Could not parse DOCX content controls", e);
    }

    log.info("processed controls");
  }

  public List<SdtInfo> listAllContentControls(WordprocessingMLPackage pkg) {
    // Collect SDTs from all relevant parts
    List<SdtElement> allSdts = new ArrayList<>();
    for (Part p : pkg.getParts().getParts().values()) {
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

  /* ---------- helpers ---------- */

  public void updateTextForContentControl(List<SdtInfo> sdtInfoList, WordprocessingMLPackage wordPackage) throws Exception {
    // Iterate through the list to find the target SdtInfo
    SdtInfo targetInfo = sdtInfoList
      .stream()
      .filter(info -> "FBI Mission".equals(info.alias())) // Match by alias or any other criteria
      .findFirst()
      .orElseThrow(() -> new RuntimeException("Target content control not found"));

    // Use the ID as a unique identifier to find the relevant SdtElement in the document
    List<Object> allContents = wordPackage.getMainDocumentPart().getContent();
    List<SdtElement> sdtElements = DocxContentControlService.findSdts(allContents); // A helper you may already have

    for (SdtElement sdt : sdtElements) {
      if (sdt.getSdtPr() != null && "FBI Mission".equals(readTag(sdt.getSdtPr()))) {
        // Found our target element, update its text
        List<Object> content = sdt.getSdtContent().getContent();
        for (Object obj : content) {
          if (obj instanceof R) { // R = Run, contains Text
            R run = (R) obj;
            for (Object runContent : run.getContent()) {
              if (runContent instanceof Text) {
                Text text = (Text) runContent;
                text.setValue("Foo Bar");
              }
            }
          }
        }
        break;
      }
    }

    log.info("finished updateTextForContentControl");

    // Save the package (persist the changes to the .docx file)
//    wordPackage.save(new java.io.File("updatedOutput.docx"));
  }


  private static List<SdtElement> findSdts(List<Object> contentTree) {
    SdtFinder finder = new SdtFinder();
    new TraversalUtil(contentTree, finder);
    return finder.getSdtList();
  }

  private static String extractPlainText(Object node) {
    List<Text> texts = new ArrayList<>();
    collectTexts(node, texts);
    return texts.stream()
      .map(Text::getValue)
      .collect(Collectors.joining(" "))
      .replaceAll("\\s+", " ")
      .trim();
  }

  private static void collectTexts(Object o, List<Text> out) {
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

  private static String readAlias(SdtPr pr) {
    if (pr == null) return "";
    // Fast path: docx4j exposes a convenience finder
    Object obj = pr.getByClass(org.docx4j.wml.SdtPr.Alias.class);
    if (obj instanceof org.docx4j.wml.SdtPr.Alias a && a.getVal() != null) {
      return a.getVal();
    }
    // Fallback: scan for JAXBElement with localPart="alias"
    for (Object o : pr.getRPrOrAliasOrLock()) {
      if (o instanceof jakarta.xml.bind.JAXBElement<?> el
        && "alias".equals(el.getName().getLocalPart())
        && el.getValue() instanceof org.docx4j.wml.SdtPr.Alias a
        && a.getVal() != null) {
        return a.getVal();
      }
    }
    return "";
  }

  private static String readTag(SdtPr pr) {
    if (pr == null || pr.getTag() == null || pr.getTag().getVal() == null) return "";
    return pr.getTag().getVal();
  }

}
