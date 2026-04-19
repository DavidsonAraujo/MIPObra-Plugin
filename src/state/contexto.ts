// Store reativo de contexto — Empresa → Obra → OS → Disciplina.
// Implementação leve sem biblioteca: Map de listeners + emit. Suficiente pro
// task pane (DOM pequeno, poucos componentes). Se crescer, migrar p/ Zustand.

export interface Empresa {
  id: string;
  nome: string; // rótulo exibido no select (Sigla ?? Nome ?? id)
}

export interface Obra {
  id: string;
  idEmpresa: string | null;
  nome: string; // Sigla - Numero - Descricao
}

export interface OS {
  id: string;
  idObra: string;
  nome: string; // Numero
}

export interface Disciplina {
  id: string;
  idOs: string;
  nome: string;
}

export interface ContextoState {
  // Listas completas (filtradas por permissão ao fazer load inicial)
  empresas: Empresa[];
  obras: Obra[]; // todas as obras que o usuário tem acesso
  osPorObra: Map<string, OS[]>; // cache por obra, carregado sob demanda
  discPorOs: Map<string, Disciplina[]>; // cache por OS, carregado sob demanda

  // Seleção ativa
  empresaId: string | null;
  obraId: string | null;
  osId: string | null;
  disciplinaId: string | null;

  // Meta
  carregando: boolean;
  erro: string | null;
}

const initialState: ContextoState = {
  empresas: [],
  obras: [],
  osPorObra: new Map(),
  discPorOs: new Map(),
  empresaId: null,
  obraId: null,
  osId: null,
  disciplinaId: null,
  carregando: false,
  erro: null,
};

let state: ContextoState = { ...initialState };
const listeners = new Set<() => void>();

export function getContexto(): ContextoState {
  return state;
}

export function subscribeContexto(fn: () => void): () => void {
  listeners.add(fn);
  return () => listeners.delete(fn);
}

function emit() {
  for (const l of listeners) l();
}

function set(patch: Partial<ContextoState>) {
  state = { ...state, ...patch };
  emit();
}

// ─── Ações ───────────────────────────────────────────────────────────────────

export function resetContexto() {
  state = { ...initialState, osPorObra: new Map(), discPorOs: new Map() };
  emit();
}

export function setEmpresas(empresas: Empresa[], obras: Obra[]) {
  set({ empresas, obras, carregando: false, erro: null });
}

export function setCarregando(v: boolean) {
  set({ carregando: v, erro: v ? null : state.erro });
}

export function setErro(msg: string) {
  set({ erro: msg, carregando: false });
}

export function cacheOS(idObra: string, lista: OS[]) {
  const novo = new Map(state.osPorObra);
  novo.set(idObra, lista);
  set({ osPorObra: novo });
}

export function cacheDisciplinas(idOs: string, lista: Disciplina[]) {
  const novo = new Map(state.discPorOs);
  novo.set(idOs, lista);
  set({ discPorOs: novo });
}

// Seleções com cascata: trocar nível superior limpa os inferiores.

export function selecionarEmpresa(id: string | null) {
  if (state.empresaId === id) return;
  set({ empresaId: id, obraId: null, osId: null, disciplinaId: null });
}

export function selecionarObra(id: string | null) {
  if (state.obraId === id) return;
  // Ao selecionar uma obra, garantimos que a empresa esteja coerente
  const obra = state.obras.find((o) => o.id === id);
  const empresaId = obra?.idEmpresa ?? state.empresaId;
  set({ empresaId, obraId: id, osId: null, disciplinaId: null });
}

export function selecionarOS(id: string | null) {
  if (state.osId === id) return;
  set({ osId: id, disciplinaId: null });
}

export function selecionarDisciplina(id: string | null) {
  if (state.disciplinaId === id) return;
  set({ disciplinaId: id });
}

// ─── Derivados ──────────────────────────────────────────────────────────────

export function obrasDaEmpresa(state: ContextoState, empresaId: string | null): Obra[] {
  if (!empresaId) return state.obras;
  return state.obras.filter((o) => o.idEmpresa === empresaId);
}

export function osDaObra(state: ContextoState, obraId: string | null): OS[] {
  if (!obraId) return [];
  return state.osPorObra.get(obraId) ?? [];
}

export function disciplinasDaOS(state: ContextoState, osId: string | null): Disciplina[] {
  if (!osId) return [];
  return state.discPorOs.get(osId) ?? [];
}
