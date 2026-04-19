/**
 * Store de lookups em memória — carregados no download e reutilizados no upload.
 * Evita re-buscar as tabelas de referência a cada operação.
 */
import type { LookupMaps } from "@/supabase/items";

let _lookups: LookupMaps | null = null;

export function setLookups(maps: LookupMaps): void {
  _lookups = maps;
}

export function getLookups(): LookupMaps | null {
  return _lookups;
}

export function clearLookups(): void {
  _lookups = null;
}
