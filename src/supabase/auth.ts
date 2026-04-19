import type { Session } from "@supabase/supabase-js";
import { supabase } from "./client";

// SSO Microsoft (MSAL) temporariamente desabilitado — ver auth.msal.ts.disabled
// para o código original. Reativar quando o Azure AD estiver operacional.

// ─── Estado de sessão reativo ────────────────────────────────────────────────

type Listener = () => void;
const listeners = new Set<Listener>();
let currentSession: Session | null = null;

export function onAuthChange(fn: Listener): () => void {
  listeners.add(fn);
  return () => listeners.delete(fn);
}

function emit() {
  for (const l of listeners) l();
}

export function getSession(): Session | null {
  return currentSession;
}

// Inicializa a sessão a partir do storage local do Supabase.
void supabase.auth.getSession().then(({ data }) => {
  currentSession = data.session;
  emit();
});

supabase.auth.onAuthStateChange((_event, session) => {
  currentSession = session;
  emit();
});

// ─── Login manual (email/senha) ──────────────────────────────────────────────

export async function signInWithPassword(email: string, password: string) {
  const { data, error } = await supabase.auth.signInWithPassword({
    email,
    password,
  });
  if (error) throw error;
  return data.session;
}

// ─── Logout ──────────────────────────────────────────────────────────────────

export async function signOut() {
  await supabase.auth.signOut();
}

// Quando reativar o SSO Microsoft:
//   1. reinstalar @azure/msal-browser (package.json)
//   2. restaurar signInWithMicrosoft() usando msal.loginPopup + supabase.auth.signInWithIdToken({ provider: "azure" })
//   3. reativar o botão em Login.ts
