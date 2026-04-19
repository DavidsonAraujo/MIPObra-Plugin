# MIP Obras — Suplemento Excel

Suplemento (Office Add-in) do Excel Desktop para carga em massa de `Item` do MIP Obras, com fluxo de **checkout/checkin** respeitando a hierarquia **Empresa → Obra → OS → Disciplina**.

> **Estado: v1.0 — todos os marcos implementados**

## Funcionalidades

- Login email/senha (SSO Microsoft pronto para ativar)
- Filtros em cascata Empresa → Obra → OS → Disciplina com permissão por perfil
- **Download (checkout)**: lock atômico dos itens, streaming em chunks de 5k linhas, suporte a 500k+ linhas
- **Dropdowns FK**: colunas de chave estrangeira com Data Validation (Tipo, Unidade, Sistema, SubSistema, Área, SubÁrea, Módulo, Pai)
- **Formatação condicional**: linhas verdes (insert), amarelas (update), vermelhas/tachadas (delete)
- **Detecção de diff por hash**: apenas linhas alteradas são enviadas ao servidor
- **Upload em lotes**: INSERT / UPDATE / DELETE com resultado por linha na coluna `_Status`
- **Liberar checkout**: botão para descartar edições e liberar locks
- Aviso de itens bloqueados por outros usuários

## Stack

- Office.js (Excel Task Pane, Desktop Windows)
- TypeScript + Vite (bundle estático)
- `@supabase/supabase-js` — mesmo backend do MIP Obras

## Requisitos

- Node 20+
- Excel Desktop (Microsoft 365) no Windows
- Acesso ao projeto Supabase do MIP Obras (URL + anon key)
- Migrations do banco aplicadas (ver abaixo)

## Setup local

```bash
cd D:/MIPObras/Pluigin
cp .env.example .env.local
# preencher VITE_SUPABASE_URL e VITE_SUPABASE_ANON_KEY
npm install
npm run dev          # Vite em https://localhost:3000
npm run sideload     # abre Excel com manifest carregado
```

## Migrations (banco de dados)

Execute no **SQL Editor do Supabase** nesta ordem:

```sql
-- 1. Colunas de checkout na tabela Item
-- conteúdo de: migrations-supabase/01_item_checkout_columns.sql

-- 2. RPCs (p_checkout_itens, p_liberar_checkout, p_upload_itens, p_liberar_checkouts_expirados)
-- conteúdo de: migrations-supabase/02_rpc_checkout_upload.sql
```

## Sideload manual no Excel

1. **Arquivo → Opções → Centro de Confiança → Configurações → Catálogos de Suplementos Confiáveis**
2. Adicione qualquer pasta de rede ou local e marque **"Mostrar no menu"**
3. Copie `manifest.xml` para essa pasta
4. **Inserir → Obter Suplementos → Meus Suplementos → Pasta Compartilhada → MIP Obras**
5. Na aba **Página Inicial**, clique em **Abrir MIP Obras**

## Publicação no tenant Microsoft 365

1. Faça o build e deploy no Vercel:
   ```bash
   npm run build
   # Configure as variáveis de ambiente no painel do Vercel
   ```
2. No `manifest.xml`, troque **todas** as ocorrências de `https://localhost:3000`
   pela URL do Vercel (ex: `https://mipobras-excel.vercel.app`)
3. Valide: `npm run validate`
4. Acesse o [Centro de Administração Microsoft 365](https://admin.microsoft.com)
   → **Configurações → Aplicativos Integrados → Carregar Aplicativo Personalizado**
5. Faça upload do `manifest.xml` atualizado
6. Atribua aos usuários/grupos desejados
7. O suplemento aparece automaticamente para os usuários no Excel — sem instalação manual

## Como usar

### Download
1. Selecione Empresa → Obra → OS → Disciplina
2. Clique **⬇ Download**
3. Os itens aparecem na sheet **Itens** com dropdowns nas colunas de FK
4. O badge **🔒 Checkout ativo** confirma que os itens estão bloqueados para você

### Editar
- **Editar**: altere qualquer célula → a linha fica amarela (`_Op = U`)
- **Inserir**: adicione uma linha no final → fica verde (`_Op = I`) automaticamente
- **Excluir**: escreva `D` na coluna `_Op` → linha fica vermelha e tachada
- A coluna `Id` é somente-leitura (não altere)

### Upload
1. Clique **⬆ Upload de Dados**
2. O sistema detecta automaticamente as linhas alteradas por hash
3. Valida localmente (campos obrigatórios, FKs, tipos)
4. Envia em lotes de 500 linhas
5. Resultado aparece na coluna `_Status`: `✓ Salvo` ou `✗ motivo do erro`
6. Linhas com erro permanecem na planilha para correção

### Liberar checkout
- Clique **🔓 Liberar sem salvar** no badge de checkout para descartar tudo e liberar os locks

## Estrutura do projeto

```
src/
  taskpane/
    index.html          ← carregado pelo Excel
    main.ts             ← orquestra login/home
    styles.css          ← paleta #E8630A
    ui/
      Login.ts          ← email/senha (SSO pronto para ativar)
      Home.ts           ← orquestrador pós-login
      Filtros.ts        ← 4 selects + download + upload
      CheckoutStatus.ts ← badge de checkout + liberar
      Progresso.ts      ← barra de progresso inline
  excel/
    schema.ts           ← definição declarativa das colunas
    download.ts         ← checkout + chunks + lookups + grid
    upload.ts           ← diff + validação + lotes + _status
    hash.ts             ← cálculo e comparação de hashes
    lookups.ts          ← sheet _Lookups + data validation
    meta.ts             ← sheet _Meta (contexto + hashes)
    formatting.ts       ← formatação condicional I/U/D
    utils.ts            ← helpers Office.js
  workers/
    hash.worker.ts      ← cálculo de hash em background
  supabase/
    client.ts           ← singleton Supabase
    auth.ts             ← signInWithPassword + signOut
    contexto.ts         ← carregarPerfil, obras, OS, disciplinas
    items.ts            ← contarItens, buscarItensEmChunks, carregarLookups
    rpc.ts              ← wrappers tipados das 4 RPCs
  state/
    contexto.ts         ← store reativo de seleção
    lookups.ts          ← cache de lookups em memória
migrations-supabase/
  01_item_checkout_columns.sql
  02_rpc_checkout_upload.sql
```

## Reativar SSO Microsoft (quando disponível)

1. Instalar: `npm install @azure/msal-browser`
2. Adicionar ao `.env.local`: `VITE_MSAL_CLIENT_ID=` e `VITE_MSAL_TENANT_ID=`
3. Restaurar `signInWithMicrosoft()` em `src/supabase/auth.ts` (ver comentário no arquivo)
4. Habilitar o botão em `src/taskpane/ui/Login.ts` (remover atributo `disabled`)
5. Garantir que o provider Azure esteja ativo no painel Supabase do projeto
