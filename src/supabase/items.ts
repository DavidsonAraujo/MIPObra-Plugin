import { supabase } from "./client";
import { colunasSelect } from "@/excel/schema";

export interface FiltroItem {
  idObra: string;
  idOs: string;
  idDisciplina: string;
}

const CHUNK_SIZE = 5_000;
const MAX_ITENS = 500_000;

/**
 * Retorna o total de itens no escopo.
 * Em modo checkout, conta apenas os que o usuário possui o lock.
 */
export async function contarItens(
  filtro: FiltroItem,
  userId?: string,
): Promise<number> {
  let query = supabase
    .from("Item")
    .select("Id", { count: "exact", head: true })
    .eq("IdObra", filtro.idObra)
    .eq("idOrdemServico", filtro.idOs)
    .eq("idDisciplina", filtro.idDisciplina);

  if (userId) {
    // Modo checkout: conta apenas os itens com lock do usuário
    query = query.eq("IdUsuarioCheckout", userId);
  }

  const { count, error } = await query;
  if (error) throw error;
  return Math.min(count ?? 0, MAX_ITENS);
}

/**
 * Busca itens em chunks via paginação Supabase.
 * Em modo checkout, filtra por IdUsuarioCheckout = userId para garantir
 * que só itens com lock do usuário sejam baixados (suporte a 500k+ linhas
 * sem estourar memória da RPC).
 *
 * @param userId     — se informado, filtra por IdUsuarioCheckout (modo checkout)
 * @param onChunk    — callback recebe array de rows; pode ser async
 * @param onProgress — callback (baixados, total) para barra de progresso
 */
export async function buscarItensEmChunks(
  filtro: FiltroItem,
  total: number,
  onChunk: (rows: Record<string, unknown>[]) => Promise<void>,
  onProgress: (baixados: number, total: number) => void,
  userId?: string,
): Promise<void> {
  const campos = colunasSelect();
  let baixados = 0;

  while (baixados < total) {
    let query = supabase
      .from("Item")
      .select(campos)
      .eq("IdObra", filtro.idObra)
      .eq("idOrdemServico", filtro.idOs)
      .eq("idDisciplina", filtro.idDisciplina)
      .order("Tag", { ascending: true })
      .range(baixados, baixados + CHUNK_SIZE - 1);

    if (userId) {
      query = query.eq("IdUsuarioCheckout", userId);
    }

    const { data, error } = await query;
    if (error) throw error;
    const rows = (data ?? []) as unknown as Record<string, unknown>[];
    if (rows.length === 0) break;

    await onChunk(rows);
    baixados += rows.length;
    onProgress(baixados, total);

    if (rows.length < CHUNK_SIZE) break;
  }
}

/**
 * Carrega todos os lookups necessários para as FKs do schema em paralelo.
 * Retorna Maps de id → label para cada entidade.
 *
 * Nomes de coluna espelham o banco real (case-sensitive):
 *   ParItemTipo  → id (lower), Sigla, Descricao
 *   ParUnidade   → Id (upper), SiglaUnidade, NomeUnidade
 *   ParSistema   → Id (upper), NomeSistema
 *   ParSubSistema→ Id (upper), NomeSubsistema
 *   ParArea      → Id (upper), NomeArea      + IdParObra
 *   ParSubArea   → Id (upper), NomeSubArea   + IdParObra
 *   ParModulo    → Id (upper), NomeModulo    + IdParObra
 */
export async function carregarLookups(
  idObra: string,
): Promise<LookupMaps> {
  const [tipos, unidades, sistemas, subsistemas, areas, subareas, modulos] =
    await Promise.all([
      supabase.from("ParItemTipo").select("id, Sigla, Descricao").order("Sigla"),
      supabase.from("ParUnidade").select("Id, SiglaUnidade, NomeUnidade").order("SiglaUnidade"),
      supabase.from("ParSistema").select("Id, NomeSistema").order("NomeSistema"),
      supabase.from("ParSubSistema").select("Id, NomeSubsistema").order("NomeSubsistema"),
      supabase
        .from("ParArea")
        .select("Id, NomeArea")
        .eq("IdParObra", idObra)
        .order("NomeArea"),
      supabase
        .from("ParSubArea")
        .select("Id, NomeSubArea")
        .eq("IdParObra", idObra)
        .order("NomeSubArea"),
      supabase
        .from("ParModulo")
        .select("Id, NomeModulo")
        .eq("IdParObra", idObra)
        .order("NomeModulo"),
    ]);

  for (const r of [tipos, unidades, sistemas, subsistemas, areas, subareas, modulos]) {
    if (r.error) throw r.error;
  }

  /** Constrói um LookupMap genérico; getId e getLabel são extraídos via callbacks. */
  function toMap<T>(
    rows: T[],
    getId: (r: T) => string,
    getLabel: (r: T) => string,
  ): LookupMap {
    const id2label = new Map<string, string>();
    const label2id = new Map<string, string>();
    const opcoes: LookupOpcao[] = [];
    for (const r of rows) {
      const id = getId(r);
      const l  = getLabel(r);
      id2label.set(id, l);
      label2id.set(l, id);
      opcoes.push({ id, label: l });
    }
    return { id2label, label2id, opcoes };
  }

  return {
    ItemTipo: toMap(
      (tipos.data ?? []) as Array<{ id: string; Sigla: string | null; Descricao: string | null }>,
      (r) => r.id,
      (r) => r.Sigla ?? r.Descricao ?? r.id,
    ),
    Unidade: toMap(
      (unidades.data ?? []) as Array<{ Id: string; SiglaUnidade: string | null; NomeUnidade: string | null }>,
      (r) => r.Id,
      (r) => r.SiglaUnidade ?? r.NomeUnidade ?? r.Id,
    ),
    Sistema: toMap(
      (sistemas.data ?? []) as Array<{ Id: string; NomeSistema: string | null }>,
      (r) => r.Id,
      (r) => r.NomeSistema ?? r.Id,
    ),
    SubSistema: toMap(
      (subsistemas.data ?? []) as Array<{ Id: string; NomeSubsistema: string | null }>,
      (r) => r.Id,
      (r) => r.NomeSubsistema ?? r.Id,
    ),
    Area: toMap(
      (areas.data ?? []) as Array<{ Id: string; NomeArea: string | null }>,
      (r) => r.Id,
      (r) => r.NomeArea ?? r.Id,
    ),
    SubArea: toMap(
      (subareas.data ?? []) as Array<{ Id: string; NomeSubArea: string | null }>,
      (r) => r.Id,
      (r) => r.NomeSubArea ?? r.Id,
    ),
    Modulo: toMap(
      (modulos.data ?? []) as Array<{ Id: string; NomeModulo: string | null }>,
      (r) => r.Id,
      (r) => r.NomeModulo ?? r.Id,
    ),
    // "Pai" é preenchido depois do download com os Tags dos próprios itens baixados
    Pai: { id2label: new Map(), label2id: new Map(), opcoes: [] },
  };
}

// ─── Tipos exportados ────────────────────────────────────────────────────────

export interface LookupOpcao {
  id: string;
  label: string;
}

export interface LookupMap {
  id2label: Map<string, string>;
  label2id: Map<string, string>;
  opcoes: LookupOpcao[];
}

export type LookupMaps = Record<string, LookupMap>;
