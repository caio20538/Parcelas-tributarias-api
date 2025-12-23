package com.parcelasTributarias.controller;

import com.parcelasTributarias.dto.ExcelRequest;
import com.parcelasTributarias.service.ExcelService;
import org.springframework.core.io.InputStreamResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RestController;

import java.io.ByteArrayInputStream;

@RestController
public class ExcelController {

    private final ExcelService service;

    public ExcelController(ExcelService service) {
        this.service = service;
    }

    @PostMapping("/excel")
    public ResponseEntity<InputStreamResource> generateExcel(@RequestBody ExcelRequest excelRequest){
        ByteArrayInputStream file = service.generate(excelRequest.excelDTO(), excelRequest.parcels(), excelRequest.initialMonth());

        return ResponseEntity.ok()
                .header(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=Controle_Gerencial_Parcelas.xlsx")
                .contentType(MediaType.parseMediaType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"))
                .body(new InputStreamResource(file));
    }
}
