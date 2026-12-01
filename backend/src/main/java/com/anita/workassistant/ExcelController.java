package com.anita.workassistant;

import java.io.IOException;
import java.util.Map;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.CrossOrigin;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.bind.annotation.ExceptionHandler;
import org.springframework.http.HttpStatus;
import org.springframework.web.multipart.MultipartFile;

@RestController
@CrossOrigin(origins = "${app.frontend-origin:http://localhost:5173}")
public class ExcelController {
    private final ExcelProcessingService processingService;

    public ExcelController(ExcelProcessingService processingService) {
        this.processingService = processingService;
    }

    @PostMapping(value = "/api/reports/preview", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<?> preview(@RequestParam("drm") MultipartFile drm) throws IOException {
        validate(drm);
        return ResponseEntity.ok(processingService.preview(drm.getBytes()));
    }

    @PostMapping(value = "/api/reports/generate", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<byte[]> generate(@RequestParam("drm") MultipartFile drm) throws IOException {
        validate(drm);
        byte[] zip = processingService.generate(drm.getBytes());
        return ResponseEntity.ok().contentType(MediaType.parseMediaType("application/zip"))
                .header(HttpHeaders.CONTENT_DISPOSITION, ContentDisposition.attachment().filename("December_2026_Utilization_Reports.zip").build().toString()).body(zip);
    }

    private void validate(MultipartFile file) {
        if (file == null || file.isEmpty()) throw new IllegalArgumentException("Upload the DRM workbook.");
        String name=file.getOriginalFilename()==null?"":file.getOriginalFilename().toLowerCase();
        if (!name.endsWith(".xlsx")) throw new IllegalArgumentException("Please upload .xlsx workbooks.");
    }

    @ExceptionHandler({IllegalArgumentException.class, IllegalStateException.class})
    public ResponseEntity<Map<String,String>> handleProcessingIssue(RuntimeException ex) {
        return ResponseEntity.status(HttpStatus.BAD_REQUEST).body(Map.of("error",ex.getMessage()==null?"Could not process these workbooks.":ex.getMessage()));
    }
}
