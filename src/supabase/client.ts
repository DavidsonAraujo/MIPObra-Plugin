import { createClient, type SupabaseClient } from "@supabase/supabase-js";

const url = import.meta.env.VITE_SUPABASE_URL;
const anonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

if (!url || !anonKey) {
  throw new Error(
    "VITE_SUPABASE_URL e VITE_SUPABASE_ANON_KEY são obrigatórios. Configure o .env.local.",
  );
}

// Single shared client — Office Add-in sempre tem um único "workbook context" ativo.
// persistSession = true guarda o token em localStorage do iframe do task pane,
// sobrevivendo ao fechamento do painel enquanto o Excel estiver aberto.
export const supabase: SupabaseClient = createClient(url, anonKey, {
  auth: {
    persistSession: true,
    autoRefreshToken: true,
    detectSessionInUrl: false, // controlamos o fluxo OAuth via MSAL
    storageKey: "mipobras-excel-addin",
  },
});
