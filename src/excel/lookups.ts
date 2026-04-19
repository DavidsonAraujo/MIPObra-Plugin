/**
 * Gerencia a sheet oculta `_Lookups`.
 *
 * Estrutura de cada bloco de lookup na sheet:
 *   Coluna A  — Id (UUID)
 *   Coluna B  — Label (texto exibido nos dropdowns)
 *
 * Cada lookup ocupa um bloco separado:
 *   lkp_ItemTipo  →  linhas 2..N1
 *   lkp_Unidade   →  linhas N1+1..N2
 *   ... e assim por diante
 *
 * Os ranges nomeados (ex: "lkp_ItemTipo") apontam para a coluna B de cada
 * bloco. Esses nomes são usados diretamente nos DataValidation das colunas FK
 * da sheet "Itens".
 *
 * A coluna "Pai" é especial: só fica disponível depois do download, com as
 * Tags dos itens baixados (sem UUID — o lookup é Tag→Tag para evitar confusão).
 */

import { COLUNAS_ITEM, type LookupKey } from "./schema";
import { ensureSheet } from "./utils";
import type { LookupMaps } from "@/supabase/items";

export const SHEET_LOOKUPS = "_Lookups";

/** Prefixo dos named ranges, para não colidir com nomes do workbook. */
const PREFIX = "lkp_";

/**
 * Linhas extras além dos itens baixados para cobrir inserções futuras.
 * A data validation é aplicada em linhasItens + MARGEM_NOVAS_LINHAS,
 * garantindo que novas linhas adicionadas pelo usuário já tenham dropdown.
 */
const MARGEM_NOVAS_LINHAS = 5_000;

/**
 * (Re)cria a sheet `_Lookups` com todos os lookups e aplica Data Validation
 * nas colunas FK da sheet `Itens`.
 *
 * Deve ser chamado após o download dos itens para que "Pai" também seja
 * populado com as Tags presentes na grade.
 */
export async function popularLookups(
  lookups: LookupMaps,
  linhasItens: number,
): Promise<void> {
  await Excel.run(async (ctx) => {
    // 1) Recria a sheet de lookups do zero para garantir dados frescos.
    const lkpSheet = await ensureSheet(ctx, SHEET_LOOKUPS);
    lkpSheet.visibility = Excel.SheetVisibility.veryHidden;
    lkpSheet.getUsedRange().clear();
    await ctx.sync();

    // 2) Escreve cada lookup em sequência e anota posição para o named range.
    const blocos: Array<{ chave: LookupKey; startRow: number; count: number }> = [];
    let curRow = 0; // 0-based (linha 0 = linha 1 do Excel = cabeçalho de bloco)

    const ordemLookups: LookupKey[] = [
      "ItemTipo", "Unidade", "Sistema", "SubSistema", "Area", "SubArea", "Modulo", "Pai",
    ];

    for (const chave of ordemLookups) {
      const lkp = lookups[chave];
      if (!lkp || lkp.opcoes.length === 0) continue;

      // Cabeçalho do bloco (linha de título, visível apenas ao depurar)
      const headerRange = lkpSheet.getRangeByIndexes(curRow, 0, 1, 2);
      headerRange.values = [[`[${chave}] Id`, `[${chave}] Label`]];
      headerRange.format.font.bold = true;
      curRow++;

      const startRow = curRow;
      const rows = lkp.opcoes.map((o) => [o.id, o.label]);
      const dataRange = lkpSheet.getRangeByIndexes(curRow, 0, rows.length, 2);
      dataRange.values = rows;
      curRow += rows.length;

      blocos.push({ chave, startRow, count: rows.length });
    }

    await ctx.sync();

    // 3) Cria (ou atualiza) named ranges apontando para a coluna B de cada bloco.
    const names = ctx.workbook.names;
    names.load("items/name");
    await ctx.sync();

    const existentes = new Set(names.items.map((n) => n.name));

    for (const { chave, startRow, count } of blocos) {
      const rangeName = `${PREFIX}${chave}`;
      // getRangeByIndexes: (row, col, rowCount, colCount)
      const rangeRef = lkpSheet.getRangeByIndexes(startRow, 1, count, 1); // coluna B

      if (existentes.has(rangeName)) {
        ctx.workbook.names.getItem(rangeName).delete();
      }
      ctx.workbook.names.add(rangeName, rangeRef);
    }

    await ctx.sync();
  });

  // 4) Aplica Data Validation nas colunas FK da sheet "Itens" (se existir).
  //    Usa linhasItens + MARGEM para cobrir novas linhas inseridas após o download.
  if (linhasItens > 0) {
    await aplicarDataValidation(linhasItens + MARGEM_NOVAS_LINHAS, lookups);
  }
}

/**
 * Aplica Data Validation (in-cell dropdown) em cada coluna FK da sheet Itens.
 * Só aplica nos lookups que têm opções — se o lookup estiver vazio, remove
 * qualquer validação existente naquela coluna.
 */
async function aplicarDataValidation(
  linhasItens: number,
  lookups: LookupMaps,
): Promise<void> {
  await Excel.run(async (ctx) => {
    const itensSheet = ctx.workbook.worksheets.getItemOrNullObject("Itens");
    await ctx.sync();
    if (itensSheet.isNullObject) return;

    // Monta mapa coluna_index → LookupKey para as colunas FK
    const colunasFk = COLUNAS_ITEM
      .map((c, i) => ({ idx: i, col: c }))
      .filter(({ col }) => col.tipo === "fk" && col.lookup && col.lookup !== "Pai");

    for (const { idx, col } of colunasFk) {
      const chave = col.lookup!;
      const lkp = lookups[chave];

      // Range: da linha de dados (row 1, pós-cabeçalho) até o fim dos itens
      // +1 porque linha 0 = cabeçalho
      const dataRange = itensSheet.getRangeByIndexes(1, idx, linhasItens, 1);

      if (!lkp || lkp.opcoes.length === 0) {
        dataRange.dataValidation.clear();
        continue;
      }

      const rangeName = `${PREFIX}${chave}`;
      dataRange.dataValidation.rule = {
        list: {
          inCellDropDown: true,
          source: `=${rangeName}`,
        },
      };
      dataRange.dataValidation.errorAlert = {
        message: `Selecione um valor válido da lista de ${chave}.`,
        showAlert: true,
        style: Excel.DataValidationAlertStyle.warning,
        title: "Valor inválido",
      };
      dataRange.dataValidation.prompt = {
        showPrompt: false,
        message: "",
        title: "",
      };
    }

    await ctx.sync();
  });
}

/**
 * Após o download, popula o lookup "Pai" com as Tags dos itens baixados
 * (Id coluna A, Tag coluna B) e atualiza o named range + data validation.
 */
export async function popularLookupPai(
  pares: Array<{ id: string; tag: string }>,
  linhasItens: number,
): Promise<void> {
  if (pares.length === 0) return;

  await Excel.run(async (ctx) => {
    const lkpSheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_LOOKUPS);
    await ctx.sync();
    if (lkpSheet.isNullObject) return;

    // Encontra a última linha usada e acrescenta o bloco Pai abaixo.
    const used = lkpSheet.getUsedRange();
    used.load("rowCount");
    await ctx.sync();

    const startRow = used.rowCount + 1; // +1 para linha de cabeçalho
    const headerRange = lkpSheet.getRangeByIndexes(startRow, 0, 1, 2);
    headerRange.values = [["[Pai] Id", "[Pai] Label (Tag)"]];
    headerRange.format.font.bold = true;

    const dataRows = pares.map((p) => [p.id, p.tag]);
    const dataRange = lkpSheet.getRangeByIndexes(startRow + 1, 0, dataRows.length, 2);
    dataRange.values = dataRows;

    const labelRange = lkpSheet.getRangeByIndexes(startRow + 1, 1, dataRows.length, 1);
    const names = ctx.workbook.names;
    names.load("items/name");
    await ctx.sync();

    const existentes = new Set(names.items.map((n) => n.name));
    const rangeName = `${PREFIX}Pai`;
    if (existentes.has(rangeName)) {
      ctx.workbook.names.getItem(rangeName).delete();
    }
    ctx.workbook.names.add(rangeName, labelRange);
    await ctx.sync();

    // Aplica data validation na coluna Pai da sheet Itens
    const paiColIdx = COLUNAS_ITEM.findIndex((c) => c.campo === "IdPai");
    if (paiColIdx >= 0 && linhasItens > 0) {
      const itensSheet = ctx.workbook.worksheets.getItemOrNullObject("Itens");
      await ctx.sync();
      if (!itensSheet.isNullObject) {
        // +MARGEM para cobrir linhas novas adicionadas após o download
        const paiRange = itensSheet.getRangeByIndexes(
          1, paiColIdx, linhasItens + MARGEM_NOVAS_LINHAS, 1,
        );
        paiRange.dataValidation.rule = {
          list: { inCellDropDown: true, source: `=${rangeName}` },
        };
        await ctx.sync();
      }
    }
  });
}

/** Remove todos os named ranges de lookup do workbook. */
export async function limparLookups(): Promise<void> {
  await Excel.run(async (ctx) => {
    const names = ctx.workbook.names;
    names.load("items/name");
    await ctx.sync();
    for (const n of names.items) {
      if (n.name.startsWith(PREFIX)) n.delete();
    }
    await ctx.sync();
  });
}
