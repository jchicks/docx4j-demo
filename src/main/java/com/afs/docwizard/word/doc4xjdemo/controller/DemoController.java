package com.afs.docwizard.word.doc4xjdemo.controller;

import com.afs.docwizard.word.doc4xjdemo.service.DocxContentControlService;
import io.swagger.v3.oas.annotations.Operation;
import io.swagger.v3.oas.annotations.responses.ApiResponse;
import io.swagger.v3.oas.annotations.responses.ApiResponses;
import lombok.RequiredArgsConstructor;
import org.springframework.core.io.Resource;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

@RestController
@RequestMapping("/api/files")
@RequiredArgsConstructor
public class DemoController {

  private final DocxContentControlService docxContentControlService;

  @Operation(summary = "Get a sample file", description = "Returns a demo file as a resource.")
  @ApiResponses(value = {
    @ApiResponse(responseCode = "200", description = "Successfully retrieved the file"),
    @ApiResponse(responseCode = "404", description = "File not found")
  })
  @GetMapping("/sample-file")
  public ResponseEntity<Resource> getFile() {
    // Adjust the file path to point to the file you wish to return
//    Resource file = resourceLoader.getResource("classpath:static/sample.txt");

//    if (file.exists()) {
//      return ResponseEntity.ok(file);
//    } else {
//      return ResponseEntity.notFound().build();
//    }

    docxContentControlService.retrieveTemplate();


    return ResponseEntity.notFound().build();
  }
}
