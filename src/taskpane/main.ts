import { getSession, onAuthChange } from "@/supabase/auth";
import { renderLogin } from "@/taskpane/ui/Login";
import { renderHome } from "@/taskpane/ui/Home";

// Office.js precisa ser inicializado antes de qualquer API do Excel.
// Fora do contexto do Excel (ex: abrir URL no navegador) o ready nunca resolve,
// então protegemos com timeout para permitir debug da UI standalone.
const officeReady = new Promise<void>((resolve) => {
  const t = window.setTimeout(() => resolve(), 1500);
  Office.onReady(() => {
    window.clearTimeout(t);
    resolve();
  });
});

async function main() {
  await officeReady;

  const root = document.getElementById("root")!;
  const btnSair = document.getElementById("btn-sair") as HTMLButtonElement;

  let cleanup: (() => void) | null = null;

  function render() {
    cleanup?.();
    cleanup = null;
    const session = getSession();
    root.innerHTML = "";
    if (session) {
      btnSair.hidden = false;
      cleanup = renderHome(root, session);
    } else {
      btnSair.hidden = true;
      renderLogin(root);
    }
  }

  btnSair.addEventListener("click", async () => {
    const { signOut } = await import("@/supabase/auth");
    await signOut();
  });

  onAuthChange(render);
  render();
}

main().catch((err) => {
  const root = document.getElementById("root")!;
  root.innerHTML = `<div class="alert alert-error">Falha ao iniciar o suplemento. Recarregue o painel.</div>`;
  if (import.meta.env.DEV) {
    console.error("[main] erro de inicialização:", err);
  }
});
