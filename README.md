# Rendix — Income & Invoice Tracker

Landing page estática para vender o template Excel “Freelancer Income & Invoice Tracker”.

## Arquitetura

Este projeto é deliberadamente **frontend-only**. Não utiliza Netlify, Express, tRPC,
Drizzle, MySQL, base de dados, autenticação ou endpoints `/api`. O checkout é um link
externo configurado através de `VITE_CHECKOUT_URL` quando a venda estiver pronta.

## Desenvolvimento e build

```bash
pnpm install
pnpm dev:static
pnpm check
pnpm build:static
```

O build final é criado em `dist/public/` e pode ser publicado diretamente no Cloudflare
Pages. No Cloudflare Pages, use:

- **Production branch:** `main`
- **Build command:** `pnpm build:static`
- **Build output directory:** `dist/public`
- **Node version:** 20 ou superior

O ficheiro `client/public/_redirects` mantém as rotas `/privacidade` e `/termos` a funcionar
numa SPA estática. O workbook e o checklist de checkout encontram-se na raiz do repositório.
