package com.afs.docwizard.word.doc4xjdemo.service;

import com.afs.docwizard.word.doc4xjdemo.dto.SdtInfo;
import lombok.Getter;
import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.docx4j.wml.*;
import org.springframework.beans.factory.annotation.Value;
import jakarta.xml.bind.JAXBElement;
import org.docx4j.TraversalUtil;
import org.docx4j.XmlUtils;
import org.docx4j.finders.SdtFinder;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.Part;
import org.docx4j.openpackaging.parts.WordprocessingML.MainDocumentPart;

import org.springframework.core.io.FileSystemResource;
import org.springframework.core.io.Resource;
import org.springframework.stereotype.Service;

import java.io.File;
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

  public FileSystemResource retrieveTemplate() {
    try (InputStream in = templateResource.getInputStream()) {
      var pkg = WordprocessingMLPackage.load(in);
      var controls = listAllContentControls(pkg);

      updateTextForContentControl(controls, pkg);

      log.info("processed controls successfully.");

      File tempFile = File.createTempFile("updated-template", ".docx");
      tempFile.deleteOnExit(); // Schedule this file to be deleted when the JVM exits
      pkg.save(tempFile);

      log.info("processed controls");

      return new FileSystemResource(tempFile);
    }
    catch (Exception e) {
      log.error("Failed to read content controls from {}", templateResource, e);
      throw new IllegalStateException("Could not parse DOCX content controls", e);
    }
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
    // Find the target SdtInfo based on alias or another criterion
    SdtInfo targetInfo = sdtInfoList
      .stream()
      .filter(info -> "FBI Mission".equals(info.alias()))
      .findFirst()
      .orElseThrow(() -> new RuntimeException("Target content control not found"));

    // Retrieve all SdtElements in the document
    List<Object> allContents = wordPackage.getMainDocumentPart().getContent();
    List<SdtElement> sdtElements = DocxContentControlService.findSdts(allContents); // Use helper method to find content controls

    var sdt = sdtElements.get(3);
    var sdtContentList = sdt.getSdtContent();
    var content = sdtContentList.getContent();
    var para = content.get(0);
    var runContent = ((P)para).getContent();

    var run = ((R)runContent.get(0)).getContent();

    JAXBElement<?> jaxbElement = (JAXBElement<?>) run.get(0);

    Text text = (Text) jaxbElement.getValue();
    text.setValue("Updated Text");

//    for (SdtElement sdt : sdtElements) {
//      if (sdt.getSdtPr() != null && "FBI Mission".equals(readTag(sdt.getSdtPr()))) {
//        // Found the target SdtElement
//        System.out.println("Found target SdtElement with alias: " + readTag(sdt.getSdtPr()));
//
//        // Perform depth-first traversal to locate and update the Text node
//        depthFirstTraversalAndUpdate(sdt.getSdtContent().getContent(), "Foo Bar");
//
//        break;
//      }
//    }

    // Save the Word document with updates
//    wordPackage.save(new java.io.File("updatedOutput.docx"));

  }

  private void depthFirstTraversalAndUpdate(Object obj, String newText) {
    if (obj instanceof List) {
      // If it's a list, recursively traverse the list elements
      List<?> contentList = (List<?>) obj;
      for (Object content : contentList) {
        depthFirstTraversalAndUpdate(content, newText);
      }
    } else if (obj instanceof P) {  // If the object is a Paragraph
      P paragraph = (P) obj;
      depthFirstTraversalAndUpdate(paragraph.getContent(), newText);
    } else if (obj instanceof R) {  // If the object is a Run
      R run = (R) obj;
      depthFirstTraversalAndUpdate(run.getContent(), newText);
    } else if (obj instanceof Text) {  // If the object is a Text node
      Text text = (Text) obj;

      // Debug: Check the current text
      log.info("Original Text: {}", text.getValue());

      // Update the text value
      text.setValue(newText);

      // Debug: Confirm the change
      log.info("Updated Text: {}", text.getValue());
    }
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
