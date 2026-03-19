package com.org.embed.controller;

import com.org.embed.dto.request.EstimationRequest;
import com.org.embed.dto.response.EstimationResponse;
import com.org.embed.dto.response.FileItem;
import com.org.embed.service.EstimationExcelService;
import com.org.embed.service.EstimationService;
import com.org.embed.service.FileHistoryService;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.File;
import java.util.List;
import java.util.Map;
import java.util.UUID;

@RestController
@RequestMapping("/api/estimation")
public class EstimationController {

    private final String uploadDir;
    private final FileHistoryService fileHistoryService;
    private final EstimationExcelService excelService;
    private final EstimationService service;

    public EstimationController(@Value("${storage.upload-dir}") String uploadDir, FileHistoryService fileHistoryService, EstimationExcelService excelService, EstimationService service) {
        this.uploadDir = uploadDir;
        this.fileHistoryService = fileHistoryService;
        this.excelService = excelService;
        this.service = service;
    }

    @PostMapping(value = "/get-estimate",  consumes = MediaType.MULTIPART_FORM_DATA_VALUE,produces = MediaType.APPLICATION_JSON_VALUE)
    public ResponseEntity<?> upload(@RequestPart("file") MultipartFile file,@RequestPart("request") EstimationRequest request) {
        try {
            if (file == null || file.isEmpty()) {
                return ResponseEntity.badRequest().body(Map.of("error", "BRD file is required"));
            }
            if (request.getMethodology() == null ||  request.getMethodology().isBlank()) {
                return ResponseEntity.badRequest()
                        .body(Map.of("error",
                                "methodology is required (agile|waterfall)"));
            }
            String methodology = request.getMethodology().trim().toLowerCase();
            if (!"agile".equals(methodology) && !"waterfall".equals(methodology)) {
                return ResponseEntity.badRequest().body(Map.of("error", "unsupported methodology. Use 'agile' or 'waterfall'"));
            }
            String docId = "doc-" + java.time.LocalDate.now().toString().replaceAll("-", "") + "-" + UUID.randomUUID().toString().substring(0,4);
            if (!request.isHistory()) {
                File saved = com.org.embed.util.FileUtil.saveMultipartFile(file, uploadDir, docId,methodology);
                System.out.println("Saved File successfully to " + saved.getAbsolutePath());
            }

            EstimationResponse resp = service.generateEstimation(file,request);
            return ResponseEntity.ok(resp);
        } catch (IllegalArgumentException iae) {
            return ResponseEntity.badRequest().body(Map.of("error", iae.getMessage()));
        } catch (Exception ex) {
            ex.printStackTrace();
            return ResponseEntity.status(500).body(Map.of("error", "Estimation failed", "details", ex.getMessage()));
        }
    }


    @GetMapping("/history")
    public ResponseEntity<List<FileItem>> getHistory() {
        return ResponseEntity.ok(fileHistoryService.listFiles());
    }

    @PostMapping(value = "/get-history", consumes = MediaType.APPLICATION_JSON_VALUE, produces = MediaType.APPLICATION_JSON_VALUE)
    public ResponseEntity<EstimationResponse> getHistory(@RequestBody FileItem request) throws Exception {
        EstimationResponse resp = service.generateHistory(request.getAbsolutePath());
        return ResponseEntity.ok(resp);
    }

    @PostMapping("/download-estimation")
    public ResponseEntity<byte[]> downloadEstimation(@RequestBody Map<String,Object> json) throws Exception {
        byte[] file = excelService.generateEstimationExcel(json);
        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION,
                        "attachment; filename=estimation.xlsx")
                .body(file);
    }
}
