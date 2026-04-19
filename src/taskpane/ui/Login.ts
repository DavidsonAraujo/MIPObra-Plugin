import { signInWithPassword } from "@/supabase/auth";

// SSO Microsoft está temporariamente desabilitado. Login aceita apenas email/senha.
// Para reativar: retirar o atributo `disabled` do botão #btn-sso e restaurar o
// listener que chama signInWithMicrosoft() (ver histórico no git).
export function renderLogin(root: HTMLElement) {
  root.innerHTML = `
    <div class="login">
      <h2>Acesso ao Sistema</h2>
      <div class="subtitulo">Entre com suas credenciais</div>

      <div class="card">
        <button id="btn-sso" class="btn btn-secondary btn-full" disabled
                title="Login com Microsoft indisponível no momento">
          <span>⧉</span> Entrar com Microsoft (indisponível)
        </button>

        <div class="field" style="margin-top:16px">
          <label>URL do Supabase</label>
          <input class="input" id="f-url" readonly />
        </div>
        <div class="field">
          <label>Email</label>
          <input class="input" id="f-email" type="email" autocomplete="username" />
        </div>
        <div class="field">
          <label>Senha</label>
          <input class="input" id="f-senha" type="password" autocomplete="current-password" />
        </div>

        <div id="erro-manual" class="alert alert-error" hidden></div>

        <div class="acoes-grid" style="margin-top:8px">
          <button id="btn-entrar" class="btn btn-primary">Entrar</button>
          <button id="btn-limpar" class="btn btn-ghost">Limpar</button>
        </div>
      </div>
    </div>
  `;

  const urlInput = root.querySelector<HTMLInputElement>("#f-url")!;
  urlInput.value = import.meta.env.VITE_SUPABASE_URL ?? "";

  // ─── Login manual ──
  const btnEntrar = root.querySelector<HTMLButtonElement>("#btn-entrar")!;
  const btnLimpar = root.querySelector<HTMLButtonElement>("#btn-limpar")!;
  const fEmail = root.querySelector<HTMLInputElement>("#f-email")!;
  const fSenha = root.querySelector<HTMLInputElement>("#f-senha")!;
  const erroManual = root.querySelector<HTMLDivElement>("#erro-manual")!;

  btnEntrar.addEventListener("click", async () => {
    erroManual.hidden = true;
    if (!fEmail.value || !fSenha.value) {
      erroManual.hidden = false;
      erroManual.textContent = "Informe email e senha.";
      return;
    }
    btnEntrar.disabled = true;
    btnEntrar.textContent = "Entrando…";
    try {
      await signInWithPassword(fEmail.value.trim(), fSenha.value);
    } catch (err) {
      erroManual.hidden = false;
      erroManual.textContent = "Credenciais inválidas ou usuário sem acesso.";
      if (import.meta.env.DEV) console.error("[login manual]", err);
    } finally {
      btnEntrar.disabled = false;
      btnEntrar.textContent = "Entrar";
    }
  });

  btnLimpar.addEventListener("click", () => {
    fEmail.value = "";
    fSenha.value = "";
    erroManual.hidden = true;
  });
}
