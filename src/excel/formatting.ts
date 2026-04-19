/**
 * Formatação condicional da sheet "Itens".
 *
 * Regras aplicadas à coluna _Op (e à linha inteira via Range estendido):
 *   _Op = "I"  → linha verde escuro  (#14532d / #dcfce7)
 *   _Op = "U"  → linha amarelo       (#713f12 / #fef9c3)
 *   _Op = "D"  → linha vermelho      (#7f1d1d / #fee2e2) + tachado
 *   _Status = ✓ → fonte verde
 *   _Status = ✗  → fonte vermelha
 *
 * As regras usam ConditionalFormat do tipo "custom" com fórmula relativa
 * à coluna _Op — funciona mesmo com 500k linhas (avaliação nativa do Excel).
 */

import { SHEET_ITENS, OP_COL_IDX, STATUS_COL_IDX } from "./download";
import { colunaParaLetra } from "./utils";

export async function aplicarFormatacaoCondicional(totalLinhas: number): Promise<void> {
  if (totalLinhas === 0) return;

  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(SHEET_ITENS);

    // Range de dados (sem cabeçalho), todas as colunas visíveis
    const totalCols = OP_COL_IDX + 2; // schema + _op + _status
    const dataRange = sheet.getRangeByIndexes(1, 0, totalLinhas, totalCols);

    // Limpa formatação condicional anterior
    dataRange.conditionalFormats.clearAll();

    const opLetra = colunaParaLetra(OP_COL_IDX);
    // A fórmula referencia a coluna _Op da PRIMEIRA coluna do range (A2 equivalente)
    // O Excel ajusta relativamente para cada linha.
    const primeiraLinha = 2; // linha 1 do Excel é o cabeçalho

    // ── DELETE: vermelho ─────────────────────────────────────────────────────
    const cfD = dataRange.conditionalFormats.add(
      Excel.ConditionalFormatType.custom,
    );
    cfD.custom.rule.formula = `=$${opLetra}${primeiraLinha}="D"`;
    cfD.custom.format.fill.color = "#7f1d1d";
    cfD.custom.format.font.color = "#fecaca";
    cfD.custom.format.font.strikethrough = true;
    cfD.priority = 1;

    // ── INSERT: verde ────────────────────────────────────────────────────────
    const cfI = dataRange.conditionalFormats.add(
      Excel.ConditionalFormatType.custom,
    );
    cfI.custom.rule.formula = `=$${opLetra}${primeiraLinha}="I"`;
    cfI.custom.format.fill.color = "#14532d";
    cfI.custom.format.font.color = "#bbf7d0";
    cfI.priority = 2;

    // ── UPDATE: amarelo ──────────────────────────────────────────────────────
    const cfU = dataRange.conditionalFormats.add(
      Excel.ConditionalFormatType.custom,
    );
    cfU.custom.rule.formula = `=$${opLetra}${primeiraLinha}="U"`;
    cfU.custom.format.fill.color = "#713f12";
    cfU.custom.format.font.color = "#fef08a";
    cfU.priority = 3;

    // ── Status OK: fonte verde ────────────────────────────────────────────────
    const statusLetra = colunaParaLetra(STATUS_COL_IDX);
    const statusRange = sheet.getRangeByIndexes(1, STATUS_COL_IDX, totalLinhas, 1);
    statusRange.conditionalFormats.clearAll();

    const cfOk = statusRange.conditionalFormats.add(
      Excel.ConditionalFormatType.custom,
    );
    cfOk.custom.rule.formula = `=LEFT($${statusLetra}${primeiraLinha},1)="✓"`;
    cfOk.custom.format.font.color = "#4ade80";
    cfOk.priority = 1;

    // ── Status Erro: fonte vermelha ───────────────────────────────────────────
    const cfErro = statusRange.conditionalFormats.add(
      Excel.ConditionalFormatType.custom,
    );
    cfErro.custom.rule.formula = `=LEFT($${statusLetra}${primeiraLinha},1)="✗"`;
    cfErro.custom.format.font.color = "#f87171";
    cfErro.priority = 2;

    await ctx.sync();
  });
}
