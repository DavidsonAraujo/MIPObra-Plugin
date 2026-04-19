/**
 * Marco 5 — Download com Checkout integrado.
 *
 * Fluxo:
 *   1. Libera locks expirados do usuário (limpeza preventiva)
 *   2. Chama RPC p_checkout_itens → lock atômico + info de bloqueados
 *   3. Carrega lookups em paralelo com o lock
 *   4. [re]Cria sheet "Itens" com cabeçalho formatado
 *   5. Busca itens em chunks (filter: IdUsuarioCheckout = userId)
 *   6. Popula lookup "Pai" com Tags dos itens baixados
 *   7. Aplica data validation nas colunas FK
 *   8. Salva contexto na _Meta (modo: "checkout")
 *   9. Retorna resultado com lista de bloqueados para exibição na UI
 *
 * O calc fica suspenso durante toda a escrita (comCalculoSuspenso).
 */

import { COLUNAS_ITEM } from "./schema";
import { comCalculoSuspenso, colunaParaLetra } from "./utils";
import { popularLookupPai, popularLookups } from "./lookups";
import { salvarMeta } from "./meta";
import { calcularESalvarHashes } from "./hash";
import { aplicarFormatacaoCondicional } from "./formatting";
import { setLookups } from "@/state/lookups";
import {
  buscarItensEmChunks,
  carregarLookups,
  contarItens,
  type LookupMaps,
} from "@/supabase/items";
import type { FiltroItem } from "@/supabase/items";
import {
  rpcCheckoutItens,
  rpcLiberarExpirados,
  type ItemBloqueado,
} from "@/supabase/rpc";

export const SHEET_ITENS = "Itens";

// Índices das colunas de controle (após as colunas do schema)
export const OP_COL_IDX     = COLUNAS_ITEM.length;
export const STATUS_COL_IDX = COLUNAS_ITEM.length + 1;
export const TOTAL_COLS     = COLUNAS_ITEM.length + 2;

// Cores
const COR_HEADER      = "#E8630A";
const COR_HEADER_TEXTO = "#FFFFFF";
const COR_READONLY    = "#1A1A1A";

export interface DownloadOpts {
  filtro: FiltroItem;
  userId: string;
  onProgress: (baixados: number, total: number, fase: string) => void;
}

export interface DownloadResult {
  totalItens: number;
  bloqueados: ItemBloqueado[];
}

/**
 * Ponto de entrada do download com checkout.
 * Lança em caso de erro fatal — o chamador deve tratar.
 */
export async function executarDownload(opts: DownloadOpts): Promise<DownloadResult> {
  const { filtro, userId, onProgress } = opts;

  // ── Fase 1: limpeza de locks expirados (preventivo) ───────────────────────
  onProgress(0, 0, "Verificando locks expirados…");
  try {
    await rpcLiberarExpirados(8);
  } catch {
    // Não fatal — continua mesmo se falhar
  }

  // ── Fase 2: checkout atômico + lookups em paralelo ────────────────────────
  onProgress(0, 0, "Fazendo checkout…");
  const [checkout, lookups] = await Promise.all([
    rpcCheckoutItens(filtro.idObra, filtro.idOs, filtro.idDisciplina),
    carregarLookups(filtro.idObra),
  ]);

  if (checkout.totalLocked === 0) {
    if (checkout.bloqueados.length > 0) {
      throw new Error(
        `Todos os ${checkout.bloqueados.length} item(ns) estão em edição por outros usuários.`,
      );
    }
    throw new Error("Nenhum item encontrado para os filtros selecionados.");
  }

  // Conta apenas os itens com lock do usuário (para paginação correta)
  const total = await contarItens(filtro, userId);

  // ── Fase 3–7: escrita no Excel (com calc suspenso) ────────────────────────
  let linhasEscritas = 0;
  const paiPares: Array<{ id: string; tag: string }> = [];

  await comCalculoSuspenso(async () => {
    // 3) Recria sheet "Itens"
    await prepararSheetItens();

    // 4) Chunks → Excel (apenas itens com lock do usuário)
    await buscarItensEmChunks(
      filtro,
      total,
      async (rows) => {
        for (const r of rows) {
          const id = r["Id"] as string | null;
          const tag = r["Tag"] as string | null;
          if (id && tag) paiPares.push({ id, tag });
        }
        await escreverChunk(rows, linhasEscritas, lookups);
        linhasEscritas += rows.length;
      },
      (baixados, tot) => onProgress(baixados, tot, "Baixando itens…"),
      userId, // filtra por IdUsuarioCheckout
    );

    // 5) Lookup Pai + data validation
    onProgress(linhasEscritas, total, "Aplicando dropdowns…");
    lookups["Pai"] = {
      id2label: new Map(paiPares.map((p) => [p.id, p.tag])),
      label2id: new Map(paiPares.map((p) => [p.tag, p.id])),
      opcoes: paiPares.map((p) => ({ id: p.id, label: p.tag })),
    };
    await popularLookups(lookups, linhasEscritas);
    await popularLookupPai(paiPares, linhasEscritas);

    // 6) Freeze header + autofit + formatação condicional
    await finalizarSheetItens(linhasEscritas);
    await aplicarFormatacaoCondicional(linhasEscritas);
  });

  // Registra evento onChanged fora do suspend (não é afetado por ele)
  await registrarEventoAlteracao();

  // ── Fase 8: _Meta ─────────────────────────────────────────────────────────
  onProgress(total, total, "Salvando metadados…");
  await salvarMeta({
    obraId: filtro.idObra,
    osId: filtro.idOs,
    disciplinaId: filtro.idDisciplina,
    userId,
    dtCheckout: new Date().toISOString(),
    totalItens: linhasEscritas,
    modo: "checkout",
  });

  // Persiste lookups em memória para o upload usar sem re-buscar
  setLookups(lookups);

  // ── Fase 9: Hashes (Marco 6) ───────────────────────────────────────────────
  if (linhasEscritas > 0) {
    onProgress(0, linhasEscritas, "Calculando hashes…");
    await calcularESalvarHashes(linhasEscritas, (proc, tot) =>
      onProgress(proc, tot, "Calculando hashes…"),
    );
  }

  return { totalItens: linhasEscritas, bloqueados: checkout.bloqueados };
}

// ─── Helpers internos ────────────────────────────────────────────────────────

/** Remove e recria a sheet "Itens" com cabeçalho formatado + colunas _op/_status. */
async function prepararSheetItens(): Promise<void> {
  await Excel.run(async (ctx) => {
    const existente = ctx.workbook.worksheets.getItemOrNullObject(SHEET_ITENS);
    await ctx.sync();
    if (!existente.isNullObject) {
      existente.delete();
      await ctx.sync();
    }

    const sheet = ctx.workbook.worksheets.add(SHEET_ITENS);
    sheet.position = 0;
    sheet.activate();

    // Cabeçalho: colunas do schema + _Op + _Status
    const header = [
      ...COLUNAS_ITEM.map((c) => c.rotulo),
      "_Op",
      "_Status",
    ];
    const headerRange = sheet.getRangeByIndexes(0, 0, 1, header.length);
    headerRange.values = [header];
    headerRange.format.fill.color = COR_HEADER;
    headerRange.format.font.color = COR_HEADER_TEXTO;
    headerRange.format.font.bold = true;
    headerRange.format.rowHeight = 22;

    // Coluna Id — fundo sutil indicando somente-leitura
    const idCol = COLUNAS_ITEM.findIndex((c) => c.campo === "Id");
    if (idCol >= 0) {
      sheet.getRangeByIndexes(0, idCol, 1, 1).format.fill.color = COR_READONLY;
    }

    // Cabeçalhos _Op e _Status com fundo diferenciado
    sheet.getRangeByIndexes(0, OP_COL_IDX, 1, 2).format.fill.color = "#2A2A2A";

    await ctx.sync();
  });
}

/** Registra evento onChanged para marcar automaticamente _op = U nas linhas editadas. */
export async function registrarEventoAlteracao(): Promise<void> {
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_ITENS);
    await ctx.sync();
    if (sheet.isNullObject) return;

    sheet.onChanged.add(async (args) => {
      // Ignora mudanças nas colunas _op e _status (evita loop infinito)
      if (args.address) {
        const col = args.address.replace(/[^A-Z]/g, "");
        const opLetra     = colunaParaLetra(OP_COL_IDX);
        const statusLetra = colunaParaLetra(STATUS_COL_IDX);
        if (col === opLetra || col === statusLetra) return;
      }

      await Excel.run(async (innerCtx) => {
        const innerSheet = innerCtx.workbook.worksheets.getItem(SHEET_ITENS);
        const changed = innerSheet.getRange(args.address);
        changed.load("rowIndex, rowCount");
        await innerCtx.sync();

        const startRow = changed.rowIndex;
        const rowCount = changed.rowCount;

        // Ignora cabeçalho (row 0)
        const dataStart = Math.max(1, startRow);
        const dataCount = rowCount - (dataStart - startRow);
        if (dataCount <= 0) return;

        // Para cada linha alterada: lê Id e _op atual
        const idColIdx = COLUNAS_ITEM.findIndex((c) => c.campo === "Id");
        const checkRange = innerSheet.getRangeByIndexes(
          dataStart, 0, dataCount, OP_COL_IDX + 1,
        );
        checkRange.load("values");
        await innerCtx.sync();

        for (let i = 0; i < dataCount; i++) {
          const id  = checkRange.values[i][idColIdx];
          const op  = String(checkRange.values[i][OP_COL_IDX] ?? "").trim().toUpperCase();

          // Só marca U se tiver Id (item existente) e não estiver marcado como D ou I
          if (id && op !== "D" && op !== "I") {
            innerSheet
              .getRangeByIndexes(dataStart + i, OP_COL_IDX, 1, 1)
              .values = [["U"]];
          }
          // Linha sem Id e sem op → INSERT automático
          if (!id && !op) {
            innerSheet
              .getRangeByIndexes(dataStart + i, OP_COL_IDX, 1, 1)
              .values = [["I"]];
          }
        }
        await innerCtx.sync();
      });
    });
    await ctx.sync();
  });
}

/**
 * Escreve um chunk de rows na sheet "Itens", resolvendo FKs para labels.
 * Usa getRangeByIndexes para escrita em bloco (muito mais rápido que célula a célula).
 */
async function escreverChunk(
  rows: Record<string, unknown>[],
  offsetLinha: number,
  lookups: LookupMaps,
): Promise<void> {
  if (rows.length === 0) return;

  const valores: (string | number | boolean | null)[][] = rows.map((row) =>
    COLUNAS_ITEM.map((col) => {
      const raw = row[col.campo] ?? null;

      if (raw === null || raw === undefined) return null;

      // Resolve FK: exibe o label em vez do UUID
      if (col.tipo === "fk" && col.lookup) {
        const lkp = lookups[col.lookup];
        if (lkp) {
          return lkp.id2label.get(String(raw)) ?? String(raw);
        }
      }

      // Boolean → texto legível
      if (col.tipo === "boolean") return raw ? "Sim" : "Não";

      // Número — garante tipo numérico para formatação Excel funcionar
      if (col.tipo === "number") {
        const n = parseFloat(String(raw).replace(",", "."));
        return isNaN(n) ? null : n;
      }

      return String(raw);
    }),
  );

  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(SHEET_ITENS);
    // +1 porque linha 0 = cabeçalho
    const startRow = offsetLinha + 1;
    const range = sheet.getRangeByIndexes(startRow, 0, valores.length, COLUNAS_ITEM.length);
    range.values = valores;

    // Aplica formatos numéricos nas colunas configuradas
    for (let ci = 0; ci < COLUNAS_ITEM.length; ci++) {
      const col = COLUNAS_ITEM[ci];
      if (col.formato) {
        const colRange = sheet.getRangeByIndexes(startRow, ci, valores.length, 1);
        colRange.numberFormat = [[col.formato]];
      }
    }

    // Linhas alternadas leve para legibilidade
    for (let ri = 0; ri < valores.length; ri++) {
      if ((offsetLinha + ri) % 2 === 1) {
        sheet
          .getRangeByIndexes(startRow + ri, 0, 1, COLUNAS_ITEM.length)
          .format.fill.color = "#F2F2F2";
      }
    }

    ctx.application.suspendScreenUpdatingUntilNextSync();
    await ctx.sync();
  });
}

/** Freeze da primeira linha, larguras e seleção da célula A2. */
async function finalizarSheetItens(totalLinhas: number): Promise<void> {
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(SHEET_ITENS);
    sheet.freezePanes.freezeRows(1);

    // Larguras das colunas do schema
    for (let ci = 0; ci < COLUNAS_ITEM.length; ci++) {
      const col = COLUNAS_ITEM[ci];
      if (col.largura) {
        sheet.getRangeByIndexes(0, ci, totalLinhas + 1, 1)
          .format.columnWidth = col.largura * 7;
      }
    }

    // Colunas de controle
    sheet.getRangeByIndexes(0, OP_COL_IDX, totalLinhas + 1, 1)
      .format.columnWidth = 42;
    sheet.getRangeByIndexes(0, STATUS_COL_IDX, totalLinhas + 1, 1)
      .format.columnWidth = 200;

    sheet.getRangeByIndexes(1, 0, 1, 1).select();
    await ctx.sync();
  });
}
