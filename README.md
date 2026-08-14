# Controle Financeiro

Livro-caixa pessoal em React + Vite, pronto para rodar localmente ou publicar na Vercel.

## Rodando localmente

```bash
npm install
npm run dev
```

Abre em `http://localhost:5173`.

## Build de produção

```bash
npm run build
npm run preview
```

## Deploy na Vercel

1. Suba esta pasta para um repositório no GitHub (ou use `vercel` via CLI direto na pasta).
2. Na Vercel, clique em "Add New Project" e importe o repositório.
3. A Vercel detecta automaticamente que é um projeto Vite — não precisa configurar nada (build command `vite build`, output `dist`).
4. Clique em Deploy.

Ou, pela CLI, dentro da pasta do projeto:

```bash
npm install -g vercel
vercel
```

## ⚠️ Sobre o armazenamento (leia antes de usar com várias pessoas)

Esta versão troca o `window.storage` (que existia só dentro dos artifacts da Claude) por
`localStorage`, que é **local ao navegador de cada pessoa**. Isso muda o comportamento
de uma forma importante:

- **Cada visitante do site tem seu próprio localStorage, isolado.** Se você e um amigo
  abrirem o mesmo link em celulares diferentes, os dados de vocês **não se misturam nem
  se veem** — cada um só enxerga o que foi cadastrado no próprio aparelho/navegador.
- **O login de administrador (`Epuser` / `Fi121999@`) só vai listar contas que foram
  criadas naquele mesmo navegador.** Ele não consegue ver o extrato de alguém que
  cadastrou a conta em outro celular, porque não existe mais um servidor comum
  guardando os dados de todo mundo — cada navegador guarda só os seus.
- Se limpar os dados do navegador (ou usar aba anônima), os dados salvos ali se perdem.
- Isso é uma limitação de qualquer site 100% estático (sem backend/banco de dados) —
  não é algo que dê pra contornar só no front-end. Se o objetivo é o admin realmente
  ver os dados de várias pessoas em aparelhos diferentes, seria necessário um banco de
  dados de verdade (ex: Supabase, Firebase, ou uma API própria) por trás do app.

Fora esse ponto, todo o resto do app funciona exatamente como antes: cadastro/login,
lançar entradas e saídas, filtros, exportar extrato em Excel, foto de perfil e o painel
de administrador (dentro do navegador de quem usa).
