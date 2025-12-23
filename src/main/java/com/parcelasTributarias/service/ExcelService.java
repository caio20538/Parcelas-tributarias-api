package com.parcelasTributarias.service;

import com.parcelasTributarias.dto.ExcelDTO;
import lombok.extern.slf4j.Slf4j;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.List;
import java.util.Locale;

import static com.parcelasTributarias.ExcelEnum.ExcelEnum.*;

@Service
@Slf4j
public class ExcelService {

    private static final Locale LOCALE_BR = new Locale("pt", "BR");

    public ByteArrayInputStream generate(final List<ExcelDTO> excelDTO, int parcels, Timestamp initialMonth) {
        log.info("Iniciando a criação do arquivo Controle Gerencial de Parcelamentos Tributários");

        try (var workbook = new XSSFWorkbook(); var output = new ByteArrayOutputStream()) {

            CellStyle headerStyle = createHeaderStyle(workbook);
            CellStyle cellStyle   = createCellStyle(workbook);

            createInformacoesParcelamentoSheet(workbook, excelDTO, parcels);

            XSSFSheet sheet = workbook.createSheet("Controle Gerencial");

            int startRowFirstTable = 0;
            createFirstTable(excelDTO, sheet, startRowFirstTable, headerStyle, cellStyle);

            int startRowSecondTable = excelDTO.size() + 2;
            createSecondTable(excelDTO, sheet, startRowSecondTable, headerStyle, cellStyle, parcels);

            int startRowThirdTable = startRowSecondTable + 6;
            createThirdTable(excelDTO, startRowThirdTable, headerStyle, cellStyle, parcels, sheet, initialMonth);

            autoSizeAndAdjustColumns(sheet);

            workbook.write(output);
            log.info("Arquivo criado com sucesso.");
            return new ByteArrayInputStream(output.toByteArray());

        } catch (IOException e) {
            log.error("Erro ao gerar Excel: {}", e.getMessage());
            return new ByteArrayInputStream(new byte[0]);
        }
    }

    private void createInformacoesParcelamentoSheet(
            XSSFWorkbook workbook,
            List<ExcelDTO> excelDTO,
            int parcels
    ) {
        XSSFSheet sheet = workbook.createSheet("Informações do Parcelamento");

        CellStyle headerStyle = createHeaderStyle(workbook);
        CellStyle cellStyle = createCellStyle(workbook);

        int rowNum = 0;

        // ================================
        //       TABELA 1 – CONSOLIDADA
        // ================================
        Row titleRow = sheet.createRow(rowNum++);
        Cell titleCell = titleRow.createCell(0);
        titleCell.setCellValue("Dívida Consolidada");
        titleCell.setCellStyle(headerStyle);

        sheet.addMergedRegion(new org.apache.poi.ss.util.CellRangeAddress(
                0, 0, 0, 2
        ));

        // Linhas consolidadas
        BigDecimal principal = excelDTO.stream()
                .map(ExcelDTO::value)
                .reduce(BigDecimal.ZERO, BigDecimal::add);

        BigDecimal totalFineAmount = excelDTO.stream()
                .map(ExcelDTO::fineAmount)
                .reduce(BigDecimal.ZERO, BigDecimal::add);

        BigDecimal totalInteresting = excelDTO.stream()
                .map(dto -> BigDecimal.valueOf(dto.interesting()))
                .reduce(BigDecimal.ZERO, BigDecimal::add);

        BigDecimal total = principal.add(totalFineAmount).add(totalInteresting);
        BigDecimal valorParcela = total.divide(BigDecimal.valueOf(parcels), 2, RoundingMode.HALF_UP);

        rowNum = addConsolidatedRows(sheet, rowNum, headerStyle,cellStyle, principal, totalFineAmount, totalInteresting, total, valorParcela);


        // Espaço
        rowNum += 2;

        // ================================
        //    TABELA 2 – LISTA DOS TRIBUTOS
        // ================================

        Row header = sheet.createRow(rowNum++);
        String[] headers = {
                "Código Receita", "Tributo", "Período apuração", "Vencimento",
                "Saldo originário", "Principal", "Multa", "Juros", "Valor consolidado"
        };

        for (int i = 0; i < headers.length; i++) {
            Cell cell = header.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }

        for (ExcelDTO dto : excelDTO) {
            Row row = sheet.createRow(rowNum++);

            BigDecimal valorConsolidado = dto.value()
                    .add(dto.fineAmount())
                    .add(BigDecimal.valueOf(dto.interesting()));

            row.createCell(0).setCellValue(dto.code());
            row.createCell(1).setCellValue(dto.tribute());
            row.createCell(2).setCellValue(formatMonthYear(dto.date()));
            row.createCell(3).setCellValue(formatDayMonthYear(dto.date()));

            row.createCell(4).setCellValue(dto.value().doubleValue());
            row.createCell(5).setCellValue(dto.value().doubleValue());
            row.createCell(6).setCellValue(dto.fineAmount().doubleValue());
            row.createCell(7).setCellValue(dto.interesting());
            row.createCell(8).setCellValue(valorConsolidado.doubleValue());

            for (int i = 0; i < headers.length; i++) {
                row.getCell(i).setCellStyle(cellStyle);
            }
        }

       autoSizeAndAdjustColumns(sheet);
    }


    // =============================================================
    //                     TABELA 3
    // =============================================================

    private void createThirdTable(List<ExcelDTO> excelDTO,
                                  int startRow,
                                  CellStyle headerStyle,
                                  CellStyle cellStyle,
                                  int parcels,
                                  XSSFSheet sheet,
                                  Timestamp initialMonth) {

        Row header = sheet.createRow(startRow++);
        String[] headers = {
                MES.getLabel(), PARCELA.getLabel(), SALDO_DEVEDOR.getLabel(), PRINCIPAL.getLabel(), MULTA.getLabel(),
                JUROS.getLabel(), TRD.getLabel(), VALOR_ORIGINAL.getLabel(), DATA.getLabel(), VALOR.getLabel(), ATUALIZACAO.getLabel()
        };

        for (int i = 0; i < headers.length; i++) {
            addStyledCell(header, i, headers[i], headerStyle);
        }

        BigDecimal principal       = sum(excelDTO, ExcelDTO::value);
        BigDecimal fineAmount      = sum(excelDTO, ExcelDTO::fineAmount);
        BigDecimal interestTotal   = sumDouble(excelDTO);
        BigDecimal consolidated    = principal.add(fineAmount).add(interestTotal);

        BigDecimal parcela         = consolidated.divide(BigDecimal.valueOf(parcels), 2, RoundingMode.HALF_UP);
        BigDecimal atualizacao     = parcela.negate();

        LocalDate month = initialMonth.toLocalDateTime().toLocalDate();

        for (int i = 1; i <= parcels; i++) {
            Row row = sheet.createRow(startRow++);

            addStyledCell(row, 0, formatMonthYear(toTimestamp(month)), cellStyle);
            addStyledCell(row, 1, String.valueOf(i), cellStyle);
            addStyledCell(row, 2, consolidated.toString(), cellStyle);
            addStyledCell(row, 3, principal.toString(), cellStyle);
            addStyledCell(row, 4, fineAmount.toString(), cellStyle);
            addStyledCell(row, 5, interestTotal.toString(), cellStyle);
            addStyledCell(row, 7, parcela.toString(), cellStyle);
            addStyledCell(row, 10, atualizacao.toString(), cellStyle);

            consolidated = consolidated.subtract(parcela);
            month = month.plusMonths(1);
        }
    }

    // =============================================================
    //                     TABELA 2
    // =============================================================

    private void createSecondTable(List<ExcelDTO> excelDTO,
                                   XSSFSheet sheet,
                                   int rowNum,
                                   CellStyle headerStyle,
                                   CellStyle cellStyle,
                                   int parcels) {

        Row header = sheet.createRow(rowNum++);
        addStyledCell(header, 1, "Valor Consolidado", headerStyle);
        addStyledCell(header, 2, "Valor da parcela", headerStyle);

        BigDecimal principal     = sum(excelDTO, ExcelDTO::value);
        BigDecimal fineAmount    = sum(excelDTO, ExcelDTO::fineAmount);
        BigDecimal interestTotal = sumDouble(excelDTO);
        BigDecimal total         = principal.add(fineAmount).add(interestTotal);

        BigDecimal[] values = { principal, fineAmount, interestTotal, total };
        String[] labels     = { PRINCIPAL.getLabel(), MULTA.getLabel(), JUROS.getLabel(), TOTAL.getLabel() };

        for (int i = 0; i < values.length; i++) {
            Row row = sheet.createRow(rowNum++);
            BigDecimal parcelValue = values[i].divide(BigDecimal.valueOf(parcels), 2, RoundingMode.HALF_UP);

            addStyledCell(row, 0, labels[i], headerStyle);
            addStyledCell(row, 1, values[i].toString(), cellStyle);
            addStyledCell(row, 2, parcelValue.toString(), cellStyle);
        }
    }

    // =============================================================
    //                     TABELA 1
    // =============================================================

    private void createFirstTable(List<ExcelDTO> excelDTO,
                                  XSSFSheet sheet,
                                  int rowNum,
                                  CellStyle headerStyle,
                                  CellStyle cellStyle) {

        createHeader(sheet, rowNum++, headerStyle);

        for (ExcelDTO item : excelDTO) {
            Row row = sheet.createRow(rowNum++);

            BigDecimal total = item.value()
                    .add(item.fineAmount())
                    .add(BigDecimal.valueOf(item.interesting()));

            addStyledCell(row, 0, String.valueOf(item.code()), cellStyle);
            addStyledCell(row, 1, item.tribute(), cellStyle);
            addStyledCell(row, 2, formatMonthYear(item.date()), cellStyle);
            addStyledCell(row, 3, item.value().toString(), cellStyle);
            addStyledCell(row, 4, item.fineAmount().toString(), cellStyle);
            addStyledCell(row, 5, String.valueOf(item.interesting()), cellStyle);
            addStyledCell(row, 6, total.toString(), cellStyle);
        }
    }

    // =============================================================
    //                 MÉTODOS UTILITÁRIOS
    // =============================================================

    private String formatDayMonthYear(Timestamp timestamp) {
        if (timestamp == null) {
            return "";
        }

        LocalDateTime dateTime = timestamp.toLocalDateTime();

        DateTimeFormatter formatter = DateTimeFormatter.ofPattern(
                "dd/MM/yyyy",
                new Locale("pt", "BR")
        );

        return dateTime.format(formatter);
    }


    private int addConsolidatedRows(
            XSSFSheet sheet,
            int rowNum,
            CellStyle headerStyle,
            CellStyle cellStyle,
            BigDecimal principal,
            BigDecimal multa,
            BigDecimal juros,
            BigDecimal total,
            BigDecimal valorParcela
    ) {
        // Cabeçalhos fixos
        String[] headers = {
                "Principal",
                "Multa",
                "Juros",
                "Total",
                "Quantidade",
                "Valor da Parc"
        };

        // Valores correspondentes aos headers
        Object[] values = {
                principal,
                multa,
                juros,
                total,
                null,             // quantidade — você deve inserir depois
                valorParcela
        };

        // Criar primeira linha só com cabeçalhos
        Row headerRow = sheet.createRow(rowNum++);
        for (int i = 0; i < headers.length; i++) {
            addStyledCell(headerRow, i, headers[i], headerStyle);
        }

        // Criar segunda linha com os dados
        Row valueRow = sheet.createRow(rowNum++);
        for (int i = 0; i < values.length; i++) {
            String cellValue = values[i] == null ? "" : values[i].toString();
            addStyledCell(valueRow, i, cellValue, cellStyle);
        }

        return rowNum;
    }



    private BigDecimal sum(List<ExcelDTO> list, java.util.function.Function<ExcelDTO, BigDecimal> mapper) {
        return list.stream().map(mapper).reduce(BigDecimal.ZERO, BigDecimal::add);
    }

    private BigDecimal sumDouble(List<ExcelDTO> list) {
        return list.stream()
                .map(dto -> BigDecimal.valueOf(dto.interesting()))
                .reduce(BigDecimal.ZERO, BigDecimal::add);
    }

    private Timestamp toTimestamp(LocalDate date) {
        return Timestamp.valueOf(date.atStartOfDay());
    }

    private void autoSizeAndAdjustColumns(XSSFSheet sheet) {
        for (int i = 0; i < 11; i++) {
            sheet.autoSizeColumn(i);
            int newWidth = (int) (sheet.getColumnWidth(i) * 1.2);
            sheet.setColumnWidth(i, newWidth);
        }
    }

    private String formatMonthYear(Timestamp ts) {
        if (ts == null) return "";
        DateTimeFormatter fmt = DateTimeFormatter.ofPattern("MM/yyyy", LOCALE_BR);
        return ts.toLocalDateTime().format(fmt);
    }

    private void createHeader(XSSFSheet sheet, int rowNum, CellStyle style) {
        Row row = sheet.createRow(rowNum);
        addStyledCell(row, 0, CODIGO.getLabel(), style);
        addStyledCell(row, 1, TRIBUTOS.getLabel(), style);
        addStyledCell(row, 2, PERIODO.getLabel(), style);
        addStyledCell(row, 3, VALOR_ORIGINAL.getLabel(), style);
        addStyledCell(row, 4, MULTA.getLabel(), style);
        addStyledCell(row, 5, JUROS.getLabel(), style);
        addStyledCell(row, 6, TOTAL.getLabel(), style);
    }

    private void addStyledCell(Row row, int col, String value, CellStyle style) {
        Cell cell = row.createCell(col);
        cell.setCellValue(value);
        cell.setCellStyle(style);
    }

    private CellStyle createHeaderStyle(Workbook wb) {
        CellStyle style = wb.createCellStyle();
        Font font = wb.createFont();

        font.setBold(true);
        font.setColor(IndexedColors.WHITE.getIndex());
        style.setFont(font);

        style.setFillForegroundColor(IndexedColors.GREY_50_PERCENT.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        addBorders(style);
        return style;
    }

    private CellStyle createCellStyle(Workbook wb) {
        CellStyle style = wb.createCellStyle();
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        addBorders(style);
        return style;
    }

    private void addBorders(CellStyle style) {
        style.setBorderBottom(BorderStyle.THIN);
        style.setBorderTop(BorderStyle.THIN);
        style.setBorderLeft(BorderStyle.THIN);
        style.setBorderRight(BorderStyle.THIN);
    }
}
