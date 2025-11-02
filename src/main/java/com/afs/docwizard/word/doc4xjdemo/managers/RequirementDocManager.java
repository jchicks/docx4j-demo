package com.afs.docwizard.word.doc4xjdemo.managers;

import com.afs.docwizard.word.doc4xjdemo.dto.RequirementsInfo;
import com.afs.docwizard.word.doc4xjdemo.dto.SdtInfo;
import com.afs.docwizard.word.doc4xjdemo.util.DocxUtil;
import com.afs.docwizard.word.doc4xjdemo.util.ParagraphParser;
import jakarta.annotation.PostConstruct;
import jakarta.annotation.PreDestroy;
import lombok.Getter;
import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.docx4j.jaxb.Context;
import org.docx4j.openpackaging.exceptions.Docx4JException;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.wml.*;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.beans.factory.config.ConfigurableBeanFactory;
import org.springframework.context.annotation.Scope;
import org.springframework.core.io.FileSystemResource;
import org.springframework.core.io.Resource;
import org.springframework.stereotype.Component;

import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.stream.Collectors;

import static com.afs.docwizard.word.doc4xjdemo.util.DocxUtil.*;

@Slf4j
@Component
@RequiredArgsConstructor
@Scope(ConfigurableBeanFactory.SCOPE_PROTOTYPE)
public class RequirementDocManager {

  @Getter
  @Value("classpath:templates/PWS_Editable_Form_Blank_No_Overall_Doc_Cntrl3.docx")
  private Resource templateResource;

  private List<SdtInfo> controlList = null;

  private Map<String, SdtElement> controlMap = null;

  private WordprocessingMLPackage wordprocessingMLPackage;

  private InputStream inputStream = null;

  /**
   * Initializes the WordprocessingMLPackage instance by loading the template resource.
   */
  @PostConstruct
  public void initialize() {
    try {
      inputStream = templateResource.getInputStream();
      wordprocessingMLPackage = WordprocessingMLPackage.load(inputStream);
      log.info("Initialized WordprocessingMLPackage from template: {}", templateResource.getFilename());

      initializeControls();
    }
    catch (Docx4JException | IOException e) {
      log.error("Failed to initialize WordprocessingMLPackage from template: {}", templateResource, e);
      throw new IllegalStateException("Could not load DOCX template", e);
    }
  }

  /**
   * Cleans up the WordprocessingMLPackage and prevents potential memory leaks.
   */
  @PreDestroy
  public void destroy() {
    if (wordprocessingMLPackage != null) {
      try {
        wordprocessingMLPackage = null; // Dereference for GC
        log.info("Cleaned up WordprocessingMLPackage for template: {}", templateResource.getFilename());
      }
      catch (Exception e) {
        log.error("Error during cleanup of WordprocessingMLPackage", e);
      }
    }
  }

  public void updateMission(RequirementsInfo requirementsInfo) {
    var lines = new ParagraphParser(requirementsInfo.getMission())
      .getParagraphs()
      .lines()
      .toList();

    if (controlMap.containsKey("FBI Mission")) {
        Optional
          .ofNullable(controlMap.get("FBI Mission"))
          .map(SdtElement::getSdtContent)
          .map(SdtContent::getContent)
          .map(List::getFirst)
          .map(paragraph -> ((P) paragraph).getContent())
          .map(runContent -> ((R) runContent.getFirst()))
          .map(R::getContent)
          .ifPresent(runContents -> {
            runContents.clear();

            ObjectFactory factory = Context.getWmlObjectFactory();

            for(int i=0, k=1; i < lines.size(); ++i, k++) {
              Text textNode = factory.createText();
              textNode.setValue(lines.get(i));
              runContents.add(textNode);

              if (k != lines.size()) {
                runContents.add(factory.createBr());
              }
            }
          });
      }
  }

  public void updatePurpose(RequirementsInfo requirementsInfo) {
    var lines = new ParagraphParser(requirementsInfo.getMission())
      .getParagraphs()
      .lines()
      .toList();

    if (controlMap.containsKey("Purpose")) {
      Optional
        .ofNullable(controlMap.get("Purpose"))
        .map(SdtElement::getSdtContent)
        .map(SdtContent::getContent)
        .map(List::getFirst)
        .map(paragraph -> ((P) paragraph).getContent())
        .map(runContent -> ((R) runContent.getFirst()))
        .map(R::getContent)
        .ifPresent(runContents -> {
          runContents.clear();

          ObjectFactory factory = Context.getWmlObjectFactory();

          for(int i=0, k=1; i < lines.size(); ++i, k++) {
            Text textNode = factory.createText();
            textNode.setValue(lines.get(i));
            runContents.add(textNode);

            if (k != lines.size()) {
              runContents.add(factory.createBr());
            }
          }
        });
    }
  }

  public Resource save() throws IOException, Docx4JException {
    File tempFile = File.createTempFile("updated-template", ".docx");
    tempFile.deleteOnExit(); // Schedule this file to be deleted when the JVM exits
    wordprocessingMLPackage.save(tempFile);

    log.info("processed controls");

    return new FileSystemResource(tempFile);
  }

  private updateSimpleControl(String key, List<String> lines) {

  }

  private void initializeControls() {
    List<Object> allContents = wordprocessingMLPackage.getMainDocumentPart().getContent();
    List<SdtElement> sdtElements = findSdts(allContents); // Use helper method to find content controls

    controlList = listAllContentControls(wordprocessingMLPackage);

    controlMap = sdtElements
      .stream()
      .filter(sdtElement -> Optional
        .ofNullable(sdtElement)
        .map(SdtElement::getSdtPr)
        .map(DocxUtil::readTag)
        .filter(name -> name != null && !name.isEmpty())
        .isPresent()
      )
      .collect(Collectors.toMap(
        sdtElement -> readTag(sdtElement.getSdtPr()),
        sdtElement -> sdtElement,
        (existing, replacement) -> existing
      ));

    log.info("Initialized Controls.  {} controls cached in map", controlMap.size());
  }
}
