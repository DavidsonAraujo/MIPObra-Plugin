import { supabase } from "./client";
import type { Empresa, Obra, OS, Disciplina } from "@/state/contexto";

const ROLE_ADMIN = "admin";

interface UsuarioPerfil {
  id: string;
  role: string | null;
}

/**
 * Carrega o perfil do usuário logado da tabela `Usuarios`.
 * Retorna null se o usuário não tiver perfil cadastrado — neste caso o task pane
 * deve exibir "Acesso negado".
 */
export async function carregarPerfil(userId: string): Promise<UsuarioPerfil | null> {
  const { data, error } = await supabase
    .from("Usuarios")
    .select("id, role")
    .eq("id", userId)
    .maybeSingle();
  if (error) throw error;
  return data as UsuarioPerfil | null;
}

/**
 * Carrega empresas + obras respeitando permissão:
 *   - Admin (role 1): todas as empresas e obras
 *   - Demais: só empresas/obras em que o usuário tem vínculo via `UsuariosParObra`
 *
 * As duas tabelas vêm em paralelo numa única chamada para minimizar round-trips.
 */
export async function carregarEmpresasEObras(perfil: UsuarioPerfil): Promise<{
  empresas: Empresa[];
  obras: Obra[];
}> {
  const isAdmin = perfil.role === ROLE_ADMIN;

  // 1) Obras permitidas (lista de IDs) — só precisa se não for admin.
  let obrasPermitidas: Set<string> | null = null;
  if (!isAdmin) {
    const { data, error } = await supabase
      .from("UsuariosParObra")
      .select("idParObra")
      .eq("idUsuario", perfil.id);
    if (error) throw error;
    obrasPermitidas = new Set((data ?? []).map((r) => r.idParObra as string));
    if (obrasPermitidas.size === 0) {
      return { empresas: [], obras: [] };
    }
  }

  // 2) Empresas + Obras em paralelo.
  const obrasQuery = supabase
    .from("ParObra")
    .select("id, idEmpresa, Sigla, Numero, Descricao")
    .order("Sigla", { ascending: true, nullsFirst: false });

  if (obrasPermitidas) {
    obrasQuery.in("id", Array.from(obrasPermitidas));
  }

  const [empresasRes, obrasRes] = await Promise.all([
    supabase.from("ParEmpresa").select("id, Nome").order("Nome", { ascending: true, nullsFirst: false }),
    obrasQuery,
  ]);

  if (empresasRes.error) throw empresasRes.error;
  if (obrasRes.error) throw obrasRes.error;

  const obrasRows = (obrasRes.data ?? []) as Array<{
    id: string;
    idEmpresa: string | null;
    Sigla: string | null;
    Numero: string | null;
    Descricao: string | null;
  }>;

  const obras: Obra[] = obrasRows.map((o) => ({
    id: o.id,
    idEmpresa: o.idEmpresa,
    nome: formatarObra(o.Sigla, o.Numero, o.Descricao),
  }));

  const empresasRows = (empresasRes.data ?? []) as Array<{
    id: string;
    Nome: string | null;
  }>;

  // Se não é admin, filtra empresas para só aquelas que possuem ao menos uma obra permitida.
  const empresasComObra = new Set(obras.map((o) => o.idEmpresa).filter(Boolean) as string[]);
  const empresasFiltradas = isAdmin
    ? empresasRows
    : empresasRows.filter((e) => empresasComObra.has(e.id));

  const empresas: Empresa[] = empresasFiltradas.map((e) => ({
    id: e.id,
    nome: e.Nome ?? e.id,
  }));

  return { empresas, obras };
}

function formatarObra(sigla: string | null, numero: string | null, descricao: string | null): string {
  const partes: string[] = [];
  if (sigla) partes.push(sigla);
  if (numero) partes.push(numero);
  if (descricao) partes.push(descricao);
  return partes.length ? partes.join(" — ") : "(sem nome)";
}

/**
 * Carrega OS de uma obra específica. Chamado sob demanda quando o usuário
 * seleciona uma obra no filtro.
 */
export async function carregarOS(idObra: string): Promise<OS[]> {
  const { data, error } = await supabase
    .from("ParOrdemServico")
    .select("id, IdObra, Numero")
    .eq("IdObra", idObra)
    .order("Numero", { ascending: true });
  if (error) throw error;
  return (data ?? []).map((r) => ({
    id: r.id as string,
    idObra: r.IdObra as string,
    nome: (r.Numero as string | null) ?? "(sem número)",
  }));
}

/**
 * Carrega disciplinas de uma OS específica. Respeita permissão se a tabela
 * `UsuariosDisciplina` existir — caso contrário, traz tudo.
 */
export async function carregarDisciplinas(idOs: string, userId: string, isAdmin: boolean): Promise<Disciplina[]> {
  const { data: todas, error } = await supabase
    .from("ParDisciplina")
    .select("id, IdOs, Nome")
    .eq("IdOs", idOs)
    .order("Nome", { ascending: true });
  if (error) throw error;

  const lista = (todas ?? []).map((r) => ({
    id: r.id as string,
    idOs: r.IdOs as string,
    nome: (r.Nome as string | null) ?? "(sem nome)",
  }));

  if (isAdmin) return lista;

  // Filtra pelas disciplinas em que o usuário tem acesso.
  const { data: perm, error: errPerm } = await supabase
    .from("UsuariosDisciplina")
    .select("idDisciplina")
    .eq("idUsuario", userId)
    .in(
      "idDisciplina",
      lista.map((d) => d.id),
    );
  if (errPerm) throw errPerm;
  const permitidas = new Set((perm ?? []).map((r) => r.idDisciplina as string));
  return lista.filter((d) => permitidas.has(d.id));
}
