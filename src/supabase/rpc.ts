/**
 * Wrappers tipados para as RPCs do MIP Obras Excel Add-in.
 * Todas as chamadas passam por aqui — centraliza tratamento de erro e tipos.
 */

import { supabase } from "./client";

// ─── Tipos de retorno ────────────────────────────────────────────────────────

export interface ItemBloqueado {
  id: string;
  tag: string;
  usuario: string;
  dtCheckout: string;
}

export interface CheckoutResult {
  /**
   * Total de itens com lock do usuário após esta chamada.
   * Os dados em si são lidos em chunks via buscarItensEmChunks()
   * para suportar volumes de 500k+ linhas sem estourar a resposta da RPC.
   */
  totalLocked: number;
  /** Itens que já estavam em edição por outro usuário. */
  bloqueados: ItemBloqueado[];
}

export interface UploadItemPayload {
  /** UUID do item existente (null para INSERT). */
  id: string | null;
  /** 'I' = insert, 'U' = update, 'D' = delete. */
  op: "I" | "U" | "D";
  // Campos do Item — FKs já como UUID
  Tag?: string;
  Revisao?: string;
  Descricao?: string;
  IdItemTipo?: string | null;
  IdUnidade?: string | null;
  IdPai?: string | null;
  flagEngenharia?: boolean;
  IdSistema?: string | null;
  IdSubSistema?: string | null;
  IdArea?: string | null;
  IdSubArea?: string | null;
  IdModulo?: string | null;
  Quantidade?: number | null;
  Peso?: number | null;
  PesoProjeto?: number | null;
  Area?: number | null;
  Comprimento?: number | null;
  Altura?: number | null;
  Largura?: number | null;
  Espessura?: number | null;
  HH?: number | null;
  Preco?: number | null;
  IdExclusivo?: string | null;
  desenhoReferencia?: string | null;
  desenhoFabricacao?: string | null;
}

export interface UploadLinhaResult {
  id: string;
  op: "I" | "U" | "D";
  status: "ok" | "erro";
  motivo: string | null;
}

export interface LiberarResult {
  liberados: number;
}

export interface ExpiradosResult {
  liberados: number;
  horas: number;
}

// ─── RPCs ────────────────────────────────────────────────────────────────────

/**
 * Faz checkout atômico: bloqueia itens livres + retorna itens já bloqueados
 * por outros usuários.
 */
export async function rpcCheckoutItens(
  idObra: string,
  idOs: string,
  idDisciplina: string,
): Promise<CheckoutResult> {
  const { data, error } = await supabase.rpc("p_checkout_itens", {
    p_obra:       idObra,
    p_os:         idOs,
    p_disciplina: idDisciplina,
  });
  if (error) throw error;

  const result = data as {
    totalLocked: number;
    bloqueados: ItemBloqueado[];
  };

  return {
    totalLocked: result.totalLocked ?? 0,
    bloqueados:  result.bloqueados ?? [],
  };
}

/**
 * Libera o checkout do usuário atual sem salvar alterações.
 */
export async function rpcLiberarCheckout(
  idObra: string,
  idOs: string,
  idDisciplina: string,
): Promise<LiberarResult> {
  const { data, error } = await supabase.rpc("p_liberar_checkout", {
    p_obra:       idObra,
    p_os:         idOs,
    p_disciplina: idDisciplina,
  });
  if (error) throw error;
  return data as LiberarResult;
}

/**
 * Envia um lote de operações (INSERT/UPDATE/DELETE) para o servidor.
 * Retorna resultado por linha — o chamador deve checar status === "erro".
 */
export async function rpcUploadItens(
  payload: UploadItemPayload[],
  idObra: string,
  idOs: string,
  idDisciplina: string,
): Promise<UploadLinhaResult[]> {
  if (payload.length === 0) return [];

  const { data, error } = await supabase.rpc("p_upload_itens", {
    p_payload:    payload,
    p_obra:       idObra,
    p_os:         idOs,
    p_disciplina: idDisciplina,
  });
  if (error) throw error;
  return (data as UploadLinhaResult[]) ?? [];
}

/**
 * Libera locks expirados. Chame ao abrir o suplemento para limpar sessões
 * abandonadas. Admin libera todos; usuário comum libera apenas os próprios.
 *
 * @param horas  — locks mais antigos que N horas serão liberados (padrão: 8h)
 */
export async function rpcLiberarExpirados(
  horas = 8,
): Promise<ExpiradosResult> {
  const { data, error } = await supabase.rpc("p_liberar_checkouts_expirados", {
    p_horas: horas,
  });
  if (error) throw error;
  return data as ExpiradosResult;
}
