/**
 * Gerencia o cálculo e comparação de hashes de linhas da sheet "Itens".
 *
 * Fluxo:
 *   - Pós-download: calcularESalvarHashes() → salva na _Meta
 *   - Pré-upload:   calcularDiff() → retorna índices das linhas alteradas
 *
 * O Web Worker processa em lotes de WORKER_CHUNK linhas para não travar
 * o event loop e permitir progresso visual.
 */

import { salvarHashes, lerHashes } from "./meta";
import { COLUNAS_ITEM } from "./schema";

// Tamanho do lote enviado ao worker por rodada
const WORKER_CHUNK = 10_000;

// Índice da coluna _op (adicionada após COLUNAS_ITEM) — não entra no hash
const OP_COL_IDX = COLUNAS_ITEM.length;

export type RowValues = (string | number | boolean | null)[];

/**
 * Calcula hashes de todas as linhas da sheet "Itens" (excluindo _op/_status)
 * usando o Web Worker, e salva na _Meta.
 *
 * @param totalLinhas — número de linhas de dados (sem cabeçalho)
 * @param onProgress  — callback(processadas, total)
 */
export async function calcularESalvarHashes(
  totalLinhas: number,
  onProgress?: (processadas: number, total: number) => void,
): Promise<void> {
  const worker = criarWorker();
  const pares: Array<{ id: string; hash: string }> = [];

  let processadas = 0;

  // Lê a sheet em lotes (Office.js) e manda cada lote pro worker
  while (processadas < totalLinhas) {
    const count = Math.min(WORKER_CHUNK, totalLinhas - processadas);

    const { ids, rows } = await lerLinhasSheet(processadas, count);
    const hashes = await hashLote(worker, rows, processadas);

    for (let i = 0; i < ids.length; i++) {
      if (ids[i]) pares.push({ id: ids[i], hash: hashes[i] });
    }

    processadas += count;
    onProgress?.(processadas, totalLinhas);
  }

  worker.terminate();
  await salvarHashes(pares);
}

/**
 * Calcula hashes das linhas atuais e compara com os salvos na _Meta.
 * Retorna o conjunto de IDs cujo conteúdo mudou desde o último download.
 *
 * Linhas novas (Id vazio) e marcadas como D são excluídas desta comparação
 * pois já têm op definido.
 */
export async function calcularDiff(
  totalLinhas: number,
  onProgress?: (processadas: number, total: number) => void,
): Promise<{ alterados: Set<string>; novos: number[]; deletar: number[] }> {
  const hashesAntigos = await lerHashes();
  const worker = criarWorker();

  const alterados = new Set<string>();
  const novos: number[] = [];
  const deletar: number[] = [];

  let processadas = 0;

  while (processadas < totalLinhas) {
    const count = Math.min(WORKER_CHUNK, totalLinhas - processadas);
    const { ids, ops, rows } = await lerLinhasSheet(processadas, count, true);
    const hashes = await hashLote(worker, rows, processadas);

    for (let i = 0; i < ids.length; i++) {
      const rowIdx = processadas + i;
      const op = (ops[i] ?? "").toString().trim().toUpperCase();

      if (!ids[i]) {
        // Linha sem Id → novo item
        if (op !== "D") novos.push(rowIdx);
        continue;
      }

      if (op === "D") {
        deletar.push(rowIdx);
        continue;
      }

      // Compara hash
      const hashAntigo = hashesAntigos.get(ids[i]);
      if (!hashAntigo || hashAntigo !== hashes[i]) {
        alterados.add(ids[i]);
      }
    }

    processadas += count;
    onProgress?.(processadas, totalLinhas);
  }

  worker.terminate();
  return { alterados, novos, deletar };
}

// ─── Helpers ─────────────────────────────────────────────────────────────────

function criarWorker(): Worker {
  return new Worker(
    new URL("../workers/hash.worker.ts", import.meta.url),
    { type: "module" },
  );
}

/**
 * Lê linhas de dados da sheet Itens (0-based, sem cabeçalho).
 * Retorna: ids (coluna Id), ops (coluna _op), rows (valores das colunas do schema).
 */
async function lerLinhasSheet(
  offset: number,
  count: number,
  incluirOp = false,
): Promise<{ ids: string[]; ops: string[]; rows: RowValues[] }> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem("Itens");
    // +1 porque linha 0 do Excel = cabeçalho
    const totalCols = incluirOp ? OP_COL_IDX + 1 : COLUNAS_ITEM.length;
    const range = sheet.getRangeByIndexes(
      offset + 1,
      0,
      count,
      totalCols,
    );
    range.load("values");
    await ctx.sync();

    const values = range.values as RowValues[];
    const idColIdx = COLUNAS_ITEM.findIndex((c) => c.campo === "Id");

    const ids: string[] = values.map((r) =>
      r[idColIdx] ? String(r[idColIdx]) : "",
    );
    const ops: string[] = incluirOp
      ? values.map((r) => (r[OP_COL_IDX] ? String(r[OP_COL_IDX]) : ""))
      : [];

    // Remove colunas _op/_status do hash (apenas schema de dados)
    const rows: RowValues[] = values.map((r) => r.slice(0, COLUNAS_ITEM.length));

    return { ids, ops, rows };
  });
}

/** Envia um lote ao worker e aguarda o resultado. */
function hashLote(
  worker: Worker,
  rows: RowValues[],
  startIdx: number,
): Promise<string[]> {
  return new Promise((resolve, reject) => {
    worker.onmessage = (
      e: MessageEvent<{ hashes: string[]; startIdx: number }>,
    ) => resolve(e.data.hashes);
    worker.onerror = (err) => reject(err);
    worker.postMessage({ rows, startIdx });
  });
}
