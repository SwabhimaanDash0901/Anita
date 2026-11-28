package com.anita.workassistant;

import java.io.IOException;
import org.springframework.http.ContentDisposition;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.CrossOrigin;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestParam;
import org.springframework.web.bind.annotation.RestController;
import org.springframework.web.multipart.MultipartFile;

@RestController
@CrossOrigin(origins = "${app.frontend-origin:http://localhost:5173}")
public class ExcelController {
    private final ExcelProcessingService processingService;

    public ExcelController(ExcelProcessingService processingService) {
        this.processingService = processingService;
    }

    @PostMapping(value = "/api/files/process", consumes = MediaType.MULTIPART_FORM_DATA_VALUE)
    public ResponseEntity<byte[]> process(@RequestParam("file") MultipartFile file) throws IOException {
        String originalName = file.getOriginalFilename() == null ? "workbook" : file.getOriginalFilename();
        String lowerName = originalName.toLowerCase();
        if (file.isEmpty()) {
            return ResponseEntity.badRequest().build();
        }
        if (!lowerName.endsWith(".xlsx") && !lowerName.endsWith(".xls")) {
            return ResponseEntity.badRequest().build();
        }

        byte[] processed = processingService.process(file.getBytes());
        String downloadName = originalName.replaceFirst("(?i)\\.(xlsx|xls)$", "") + "-processed.xlsx";
        return ResponseEntity.ok()
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                .header(HttpHeaders.CONTENT_DISPOSITION, ContentDisposition.attachment().filename(downloadName).build().toString())
                .body(processed);
    }
}
