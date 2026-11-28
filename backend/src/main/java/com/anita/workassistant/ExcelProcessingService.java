package com.anita.workassistant;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.springframework.stereotype.Service;

@Service
public class ExcelProcessingService {
    public byte[] process(byte[] input) throws IOException {
        // Starter behavior: validate that Apache POI can open the workbook, then export as .xlsx.
        // Add Anita's row/column transformations here when the exact rules are known.
        try (Workbook workbook = WorkbookFactory.create(new ByteArrayInputStream(input));
             ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            workbook.write(output);
            return output.toByteArray();
        }
    }
}
