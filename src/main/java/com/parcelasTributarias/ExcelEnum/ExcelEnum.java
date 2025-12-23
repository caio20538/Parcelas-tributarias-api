package com.parcelasTributarias.ExcelEnum;

import lombok.Getter;

@Getter
public enum ExcelEnum {
    CODIGO("Código"),
    TRIBUTOS("Tributos"),
    PERIODO("Período"),
    VALOR_ORIGINAL("Valor Original"),
    MULTA("Multa"),
    JUROS("Juros"),
    TOTAL("Total"),
    PRINCIPAL("Principal"),

    // === Cabeçalho da TABELA 3 ===
    MES("Mês"),
    PARCELA("Parc"),
    SALDO_DEVEDOR("Saldo Devedor"),
    TRD("TRD"),
    VALOR("Valor"),
    DATA("Data"),
    ATUALIZACAO("Atualização");

    private final String label;

    ExcelEnum(String label) {
        this.label = label;
    }

}
