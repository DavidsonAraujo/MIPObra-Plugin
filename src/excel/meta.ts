/**
 * Sheet oculta `_Meta` — persiste o contexto do checkout ativo e metadados
 * necessários para o diff de upload.
 *
 * Estrutura (chave=valor, uma por linha):
 *   A1  obraId        B1  <uuid>
 *   A2  osId          B2  <uuid>
 *   A3  disciplinaId  B3  <uuid>
 *   A4  userId        B4  <uuid>
 *   A5  dtCheckout    B5  <ISO timestamp>
 *   A6  totalItens    B6  <number>
 *   A7  modo          B7  "readonly" | "checkout"
 *
 * A partir da linha 10, hash por item (adicionado no Marco 6):
 *   A10  <itemId>     B10  <hash>
 *   A11  <itemId>     B11  <hash>
 *   ...
 */

import { ensureSheet } from "./utils";

export const SHEET_META = "_Meta";

export interface MetaContexto {
  obraId: string;
  osId: string;
  disciplinaId: string;
  userId: string;
  dtCheckout: string;
  totalItens: number;
  modo: "readonly" | "checkout";
}

const HASH_START_ROW = 9; // row index 0-based (linha 10 no Excel)

/** Persiste o contexto na sheet _Meta. */
export async function salvarMeta(ctx_meta: MetaContexto): Promise<void> {
  await Excel.run(async (ctx) => {
    const sheet = await ensureSheet(ctx, SHEET_META);
    sheet.visibility = Excel.SheetVisibility.veryHidden;

    sheet.getRangeByIndexes(0, 0, 7, 2).values = [
      ["obraId",        ctx_meta.obraId],
      ["osId",          ctx_meta.osId],
      ["disciplinaId",  ctx_meta.disciplinaId],
      ["userId",        ctx_meta.userId],
      ["dtCheckout",    ctx_meta.dtCheckout],
      ["totalItens",    ctx_meta.totalItens],
      ["modo",          ctx_meta.modo],
    ];

    await ctx.sync();
  });
}

/** Lê o contexto da sheet _Meta. Retorna null se não existir / estiver vazia. */
export async function lerMeta(): Promise<MetaContexto | null> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_META);
    await ctx.sync();
    if (sheet.isNullObject) return null;

    const range = sheet.getRangeByIndexes(0, 0, 7, 2);
    range.load("values");
    await ctx.sync();

    const v = range.values as (string | number)[][];
    if (!v[0][1]) return null;

    return {
      obraId:        String(v[0][1]),
      osId:          String(v[1][1]),
      disciplinaId:  String(v[2][1]),
      userId:        String(v[3][1]),
      dtCheckout:    String(v[4][1]),
      totalItens:    Number(v[5][1]),
      modo:          String(v[6][1]) as "readonly" | "checkout",
    };
  });
}

/** Salva os hashes linha a linha na _Meta (Marco 6+). */
export async function salvarHashes(pares: Array<{ id: string; hash: string }>): Promise<void> {
  if (pares.length === 0) return;
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_META);
    await ctx.sync();
    if (sheet.isNullObject) return;

    const rows = pares.map((p) => [p.id, p.hash]);
    sheet.getRangeByIndexes(HASH_START_ROW, 0, rows.length, 2).values = rows;
    await ctx.sync();
  });
}

/** Lê todos os hashes da _Meta. */
export async function lerHashes(): Promise<Map<string, string>> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_META);
    await ctx.sync();
    if (sheet.isNullObject) return new Map();

    const used = sheet.getUsedRange();
    used.load("rowCount");
    await ctx.sync();

    if (used.rowCount <= HASH_START_ROW) return new Map();

    const count = used.rowCount - HASH_START_ROW;
    const range = sheet.getRangeByIndexes(HASH_START_ROW, 0, count, 2);
    range.load("values");
    await ctx.sync();

    const mapa = new Map<string, string>();
    for (const [id, hash] of range.values as string[][]) {
      if (id) mapa.set(id, hash);
    }
    return mapa;
  });
}

/** Limpa toda a sheet _Meta (chamado ao fazer logout ou novo download). */
export async function limparMeta(): Promise<void> {
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_META);
    await ctx.sync();
    if (!sheet.isNullObject) {
      sheet.getUsedRange().clear();
      await ctx.sync();
    }
  });
}
