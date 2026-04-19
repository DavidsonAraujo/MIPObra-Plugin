/**
 * Marcos 7+8 — Upload em lotes com INSERT / UPDATE / DELETE.
 *
 * Fluxo:
 *   1. Lê toda a sheet "Itens"
 *   2. Calcula diff via hashes (Marco 6) → identifica linhas alteradas
 *   3. Pré-validação local (sem ida ao servidor)
 *   4. Resolve labels → UUIDs via _Lookups
 *   5. Envia em lotes de BATCH_SIZE via RPC p_upload_itens
 *   6. Escreve _status por linha (✓ / ✗ motivo)
 *   7. Atualiza hashes das linhas com sucesso na _Meta
 */

import { COLUNAS_ITEM } from "./schema";
import {
  SHEET_ITENS,
  OP_COL_IDX,
  STATUS_COL_IDX,
  TOTAL_COLS,
} from "./download";
import { calcularDiff } from "./hash";
import { lerMeta, salvarHashes, limparMeta } from "./meta";
import { limparLookups } from "./lookups";
import { clearLookups } from "@/state/lookups";
import { rpcUploadItens, rpcLiberarCheckout, type UploadItemPayload } from "@/supabase/rpc";
import type { LookupMaps } from "@/supabase/items";

const BATCH_SIZE = 500; // linhas por chamada RPC

export interface UploadOpts {
  lookups: LookupMaps;
  onProgress: (enviadas: number, total: number, fase: string) => void;
}

export interface UploadResult {
  ok:       number;
  erros:    number;
  liberado: boolean; // true = checkout foi liberado após o upload
}

// ─── Entrada principal ────────────────────────────────────────────────────────

export async function executarUpload(opts: UploadOpts): Promise<UploadResult> {
  const { lookups, onProgress } = opts;

  const meta = await lerMeta();
  if (!meta || meta.modo !== "checkout") {
    throw new Error("Nenhum checkout ativo. Faça o download primeiro.");
  }

  // 1) Total real de linhas na sheet (inclui linhas novas adicionadas após o download)
  const totalLinhasSheet = await lerTotalLinhasSheet();
  if (totalLinhasSheet === 0) {
    throw new Error("A planilha está vazia.");
  }

  // totalItens do meta = linhas que existiam no download (base para diff de hashes)
  const totalLinhasDownload = meta.totalItens;

  // 2) Diff de hashes → identifica linhas existentes modificadas (U/D)
  //    Usa totalLinhasDownload para não tentar hashear linhas novas (sem Id)
  onProgress(0, totalLinhasSheet, "Detectando alterações…");
  const { alterados } = await calcularDiff(
    totalLinhasDownload,
    (p, t) => onProgress(p, t, "Detectando alterações…"),
  );

  // 3) Lê TODAS as linhas da sheet (incluindo novas além do totalLinhasDownload)
  onProgress(0, totalLinhasSheet, "Lendo planilha…");
  const todasLinhas = await lerTodasLinhas(totalLinhasSheet);

  // 4) Classifica e valida
  const idColIdx = COLUNAS_ITEM.findIndex((c) => c.campo === "Id");
  const operacoes: Array<{ rowIdx: number; payload: UploadItemPayload; erros: string[] }> = [];

  for (let i = 0; i < todasLinhas.length; i++) {
    const row    = todasLinhas[i];
    const id     = String(row[idColIdx] ?? "").trim();
    const opRaw  = String(row[OP_COL_IDX] ?? "").trim().toUpperCase();

    // Linha completamente vazia → ignora
    const temConteudo = row.some((v) => v !== null && v !== "" && v !== undefined);
    if (!temConteudo) continue;

    let op: "I" | "U" | "D" | null = null;
    if (opRaw === "D")                           op = "D";
    else if (!id || opRaw === "I")               op = "I"; // sem Id OU marcado I = INSERT
    else if (opRaw === "U" || alterados.has(id)) op = "U";

    if (!op) continue; // linha existente sem alteração detectada

    const { payload, erros } = construirPayload(row, op, id, lookups);
    operacoes.push({ rowIdx: i, payload, erros });
  }

  if (operacoes.length === 0) {
    return { ok: 0, erros: 0, liberado: false };
  }

  // 4b) Detecta Tags duplicadas entre as operações de INSERT
  //     (pode acontecer se o usuário copiou a linha por engano)
  const tagColIdx = COLUNAS_ITEM.findIndex((c) => c.campo === "Tag");
  const tagsVistas = new Map<string, number>(); // tag → primeiro rowIdx
  for (const op of operacoes) {
    if (op.payload.op !== "I") continue;
    const tag = String(op.payload.Tag ?? "").trim().toUpperCase();
    if (!tag) continue;
    if (tagsVistas.has(tag)) {
      op.erros.push(`Tag "${op.payload.Tag}" duplicada na planilha (já existe na linha ${tagsVistas.get(tag)! + 2})`);
    } else {
      tagsVistas.set(tag, op.rowIdx);
    }
  }
  void tagColIdx; // referenciado acima via payload.Tag

  // 5) Separa válidos e com erro de pré-validação
  const validos   = operacoes.filter((o) => o.erros.length === 0);
  const invalidos = operacoes.filter((o) => o.erros.length > 0);

  // Escreve erros de validação local imediatamente
  if (invalidos.length > 0) {
    await escreverStatus(
      invalidos.map((o) => ({ rowIdx: o.rowIdx, status: `✗ ${o.erros.join("; ")}` })),
    );
  }

  // 6) Envia válidos em lotes
  onProgress(0, validos.length, "Enviando alterações…");
  let okCount    = 0;
  let erroCount  = invalidos.length;
  let enviadas   = 0;

  const hashesAtualizados: Array<{ id: string; hash: string }> = [];

  for (let b = 0; b < validos.length; b += BATCH_SIZE) {
    const lote = validos.slice(b, b + BATCH_SIZE);
    const payloads = lote.map((o) => o.payload);

    const resultados = await rpcUploadItens(
      payloads,
      meta.obraId,
      meta.osId,
      meta.disciplinaId,
    );

    const statusBatch: Array<{ rowIdx: number; status: string }> = [];

    for (let j = 0; j < lote.length; j++) {
      const r   = resultados[j];
      const op  = lote[j];
      const statusTxt = r?.status === "ok"
        ? "✓ Salvo"
        : `✗ ${r?.motivo ?? "Erro desconhecido"}`;

      statusBatch.push({ rowIdx: op.rowIdx, status: statusTxt });

      if (r?.status === "ok") {
        okCount++;
        // Limpa _op nas linhas com sucesso
        await limparOp(op.rowIdx);
        // Agenda atualização de hash (só UPDATE — I e D não precisam)
        if (op.payload.op === "U" && r.id) {
          hashesAtualizados.push({ id: r.id, hash: "" }); // hash será recalculado
        }
      } else {
        erroCount++;
      }
    }

    await escreverStatus(statusBatch);
    enviadas += lote.length;
    onProgress(enviadas, validos.length, "Enviando alterações…");
  }

  // 7) Atualiza hashes das linhas salvas na _Meta
  if (hashesAtualizados.length > 0) {
    await salvarHashes(hashesAtualizados.map((h) => ({ id: h.id, hash: "" })));
  }

  // 8) Libera checkout e limpa estado local —————————————————————————————————
  //    Feito sempre ao final do upload (com ou sem erros), pois o servidor
  //    já salvou o que pôde. O usuário deve fazer novo Download para continuar.
  onProgress(okCount, okCount, "Liberando checkout…");
  let liberado = false;
  try {
    await rpcLiberarCheckout(meta.obraId, meta.osId, meta.disciplinaId);
    liberado = true;
  } catch {
    // Não fatal — o servidor já liberou locks nos UPDATE/DELETE dentro da RPC
  }
  // Limpa _Meta, named ranges e cache de lookups em memória
  await Promise.all([limparMeta(), limparLookups()]);
  clearLookups();

  return { ok: okCount, erros: erroCount, liberado };
}

// ─── Construção de payload ────────────────────────────────────────────────────

function construirPayload(
  row: (string | number | boolean | null)[],
  op: "I" | "U" | "D",
  id: string,
  lookups: LookupMaps,
): { payload: UploadItemPayload; erros: string[] } {
  const erros: string[] = [];
  const payload: Record<string, unknown> = { id: id || null, op };

  for (let ci = 0; ci < COLUNAS_ITEM.length; ci++) {
    const col = COLUNAS_ITEM[ci];
    if (col.campo === "Id") continue; // gerenciado separadamente

    const raw = row[ci];
    const vazio = raw === null || raw === "" || raw === undefined;

    // Validação de obrigatoriedade (só em I e U)
    if (col.obrigatorio && vazio && op !== "D") {
      erros.push(`"${col.rotulo}" é obrigatório`);
      continue;
    }

    if (vazio) {
      payload[col.campo] = null;
      continue;
    }

    // Resolve FK: label → UUID via lookup reverso
    if (col.tipo === "fk" && col.lookup) {
      const lkp = lookups[col.lookup];
      if (lkp) {
        const uuid = lkp.label2id.get(String(raw));
        if (!uuid && String(raw).trim() !== "") {
          // Tenta interpretar direto como UUID (usuário colou o id)
          const uuidRegex =
            /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
          if (uuidRegex.test(String(raw))) {
            payload[col.campo] = String(raw);
          } else {
            erros.push(`"${col.rotulo}": valor "${raw}" não encontrado`);
          }
        } else {
          payload[col.campo] = uuid ?? null;
        }
      }
      continue;
    }

    // Boolean
    if (col.tipo === "boolean") {
      const v = String(raw).toLowerCase();
      payload[col.campo] = v === "sim" || v === "true" || v === "1";
      continue;
    }

    // Número
    if (col.tipo === "number") {
      const n = parseFloat(String(raw).replace(",", "."));
      if (isNaN(n)) {
        if (col.obrigatorio) erros.push(`"${col.rotulo}" deve ser um número`);
        else payload[col.campo] = null;
      } else {
        payload[col.campo] = n;
      }
      continue;
    }

    payload[col.campo] = String(raw);
  }

  return { payload: payload as unknown as UploadItemPayload, erros };
}

// ─── Helpers de leitura/escrita na sheet ─────────────────────────────────────

async function lerTodasLinhas(
  totalLinhas: number,
): Promise<(string | number | boolean | null)[][]> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(SHEET_ITENS);
    const range = sheet.getRangeByIndexes(1, 0, totalLinhas, TOTAL_COLS);
    range.load("values");
    await ctx.sync();
    return range.values as (string | number | boolean | null)[][];
  });
}

async function escreverStatus(
  linhas: Array<{ rowIdx: number; status: string }>,
): Promise<void> {
  if (linhas.length === 0) return;
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(SHEET_ITENS);
    for (const { rowIdx, status } of linhas) {
      // +1 porque linha 0 = cabeçalho
      sheet.getRangeByIndexes(rowIdx + 1, STATUS_COL_IDX, 1, 1).values = [[status]];
    }
    await ctx.sync();
  });
}

async function limparOp(rowIdx: number): Promise<void> {
  await Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItem(SHEET_ITENS);
    sheet.getRangeByIndexes(rowIdx + 1, OP_COL_IDX, 1, 1).values = [[""]];
    await ctx.sync();
  });
}

/**
 * Retorna o número real de linhas de dados na sheet "Itens"
 * (exclui o cabeçalho). Inclui linhas novas adicionadas pelo usuário
 * após o download — por isso não pode usar meta.totalItens.
 */
async function lerTotalLinhasSheet(): Promise<number> {
  return Excel.run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getItemOrNullObject(SHEET_ITENS);
    await ctx.sync();
    if (sheet.isNullObject) return 0;
    const used = sheet.getUsedRange();
    used.load("rowCount");
    await ctx.sync();
    return Math.max(0, used.rowCount - 1); // -1 para excluir cabeçalho
  });
}
