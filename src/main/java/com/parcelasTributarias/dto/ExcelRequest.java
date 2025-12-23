package com.parcelasTributarias.dto;

import java.sql.Timestamp;
import java.util.List;

public record ExcelRequest(List<ExcelDTO> excelDTO, int parcels, Timestamp initialMonth) {
}
