/**
 * Schema declarativo das colunas da tabela `Item` exibidas no Excel.
 *
 * Ao longo dos marcos, esta lista é a fonte única da verdade para:
 *   - Ordem e cabeçalho da sheet "Itens"
 *   - Tipos de dado (formatação, conversão string⇄DB)
 *   - Quais colunas recebem Data Validation (FK)
 *   - Campos obrigatórios na validação do upload
 *   - Colunas somente-leitura (Id) no upload
 *
 * No Marco 3 (read-only) começamos com um subconjunto representativo; adicionar
 * colunas restantes é trivial — basta incluir aqui, sem tocar no resto do código.
 */

export type LookupKey =
  | "ItemTipo"
  | "Unidade"
  | "Sistema"
  | "SubSistema"
  | "Area"
  | "SubArea"
  | "Modulo"
  | "Pai";

export interface ColunaSchema {
  /** Nome da coluna na tabela Supabase `Item` (case-sensitive). */
  campo: string;
  /** Rótulo exibido no cabeçalho do Excel (pt-BR). */
  rotulo: string;
  /** Tipo lógico — orienta conversão e formatação na célula. */
  tipo: "uuid" | "text" | "number" | "boolean" | "date" | "fk";
  /** Se `tipo === "fk"`, identifica o conjunto de lookup a usar. */
  lookup?: LookupKey;
  /** Largura sugerida em caracteres. */
  largura?: number;
  /** Campo obrigatório (validação no upload). */
  obrigatorio?: boolean;
  /** `true` = célula não editável (preenchida pelo servidor). */
  somenteLeitura?: boolean;
  /** Formatação Excel (ex: "0.00", "0", "dd/mm/yyyy"). */
  formato?: string;
}

export const COLUNAS_ITEM: ColunaSchema[] = [
  // ─── Identidade ─────────────────────────────────────────────────────────
  { campo: "Id", rotulo: "Id", tipo: "uuid", largura: 36, somenteLeitura: true },
  { campo: "Tag", rotulo: "Tag", tipo: "text", largura: 20, obrigatorio: true },
  { campo: "Revisao", rotulo: "Revisão", tipo: "text", largura: 10 },
  { campo: "Descricao", rotulo: "Descrição", tipo: "text", largura: 45, obrigatorio: true },
  { campo: "IdItemTipo", rotulo: "Tipo", tipo: "fk", lookup: "ItemTipo", largura: 14, obrigatorio: true },
  { campo: "IdUnidade", rotulo: "Unidade", tipo: "fk", lookup: "Unidade", largura: 12 },
  { campo: "IdPai", rotulo: "Pai (Tag)", tipo: "fk", lookup: "Pai", largura: 18 },
  { campo: "flagEngenharia", rotulo: "Engenharia?", tipo: "boolean", largura: 12 },

  // ─── Localização ────────────────────────────────────────────────────────
  { campo: "IdSistema", rotulo: "Sistema", tipo: "fk", lookup: "Sistema", largura: 16 },
  { campo: "IdSubSistema", rotulo: "SubSistema", tipo: "fk", lookup: "SubSistema", largura: 16 },
  { campo: "IdArea", rotulo: "Área", tipo: "fk", lookup: "Area", largura: 14 },
  { campo: "IdSubArea", rotulo: "SubÁrea", tipo: "fk", lookup: "SubArea", largura: 14 },
  { campo: "IdModulo", rotulo: "Módulo", tipo: "fk", lookup: "Modulo", largura: 14 },

  // ─── Dimensões ──────────────────────────────────────────────────────────
  { campo: "Quantidade", rotulo: "Quantidade", tipo: "number", formato: "0.##", largura: 12 },
  { campo: "Peso", rotulo: "Peso", tipo: "number", formato: "0.##", largura: 10 },
  { campo: "PesoProjeto", rotulo: "Peso Projeto", tipo: "number", formato: "0.##", largura: 12 },
  { campo: "Area", rotulo: "Área (m²)", tipo: "number", formato: "0.##", largura: 10 },
  { campo: "Comprimento", rotulo: "Comprimento", tipo: "number", formato: "0.##", largura: 12 },
  { campo: "Altura", rotulo: "Altura", tipo: "number", formato: "0.##", largura: 10 },
  { campo: "Largura", rotulo: "Largura", tipo: "number", formato: "0.##", largura: 10 },
  { campo: "Espessura", rotulo: "Espessura", tipo: "number", formato: "0.##", largura: 10 },
  { campo: "HH", rotulo: "HH", tipo: "number", formato: "0.##", largura: 8 },
  { campo: "Preco", rotulo: "Preço", tipo: "number", formato: "0.00", largura: 10 },

  // ─── Referências ────────────────────────────────────────────────────────
  { campo: "IdExclusivo", rotulo: "Id Exclusivo", tipo: "text", largura: 18 },
  { campo: "desenhoReferencia", rotulo: "Des. Referência", tipo: "text", largura: 20 },
  { campo: "desenhoFabricacao", rotulo: "Des. Fabricação", tipo: "text", largura: 20 },
];

/** Mapa de campo → schema para lookup O(1) em outros módulos. */
export const SCHEMA_POR_CAMPO = new Map<string, ColunaSchema>(
  COLUNAS_ITEM.map((c) => [c.campo, c]),
);

/** Lista distinta de lookups necessários, derivada do schema. */
export function lookupsNecessarios(): LookupKey[] {
  const set = new Set<LookupKey>();
  for (const c of COLUNAS_ITEM) {
    if (c.tipo === "fk" && c.lookup) set.add(c.lookup);
  }
  return Array.from(set);
}

/** Colunas selecionadas na query SELECT (evita `select("*")`). */
export function colunasSelect(): string {
  return COLUNAS_ITEM.map((c) => `"${c.campo}"`).join(",");
}

// Colunas técnicas adicionadas no Excel após as do schema:
//   _op       — marcação de operação (vazio | U | I | D)         — Marco 5+
//   _status   — resultado do último upload (✓ / ✗ motivo)        — Marco 7+
// Nesta fase read-only, elas não são escritas. Os índices 0..N-1
// correspondem a COLUNAS_ITEM; _op e _status virão depois.
