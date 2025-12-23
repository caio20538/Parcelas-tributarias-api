package com.parcelasTributarias.dto;

import java.math.BigDecimal;
import java.sql.Timestamp;

public record ExcelDTO(int code, String tribute, Timestamp date, BigDecimal value, BigDecimal fineAmount, double interesting) {
}
