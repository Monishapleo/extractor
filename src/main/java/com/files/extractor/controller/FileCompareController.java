package com.files.extractor.controller;

import com.files.extractor.service.SmartCompareService;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpStatus;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

import java.util.Map;

@RestController
@RequestMapping("/api/compare")
public class FileCompareController {

    @Autowired
    private SmartCompareService smartCompareService;

    @PostMapping
    public ResponseEntity<?> compareFiles(
            @RequestParam("excel") MultipartFile excelFile,
            @RequestParam("pdf") MultipartFile pdfFile) {

        System.out.println("Excel size : "+excelFile.getSize());
        System.out.println("Pdf size : "+pdfFile.getSize());
        try {
            Map<String, Object> result = smartCompareService.compare(excelFile, pdfFile);
            return ResponseEntity.ok(result);
        } catch (Exception e) {
            System.out.println("Exception : "+e.getMessage());
            return ResponseEntity.status(HttpStatus.INTERNAL_SERVER_ERROR)
                    .body("Error: " + e.getMessage());
        }
    }
}
