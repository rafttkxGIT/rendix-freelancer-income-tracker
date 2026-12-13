# Checklist manual — Rendix

## Estado atual

A landing page e o ficheiro `.xlsx` já estão preparados. O checkout ainda não está ligado porque não tenho acesso à sua conta, identidade, dados bancários nem definições fiscais. Os três botões de compra mostram uma mensagem honesta enquanto `VITE_CHECKOUT_URL` estiver vazio.

## Plataforma recomendada agora: Gumroad

A documentação oficial da Lemon Squeezy informa atualmente que a plataforma deixou de aceitar novas inscrições e que será encerrada em 31 de março de 2027. Por isso, para uma nova venda deste produto, a opção prática é criar o produto no Gumroad ou escolher outro checkout digital que esteja ativo para si.

Fontes oficiais consultadas em 13/12/2026:

- [Gumroad — adicionar produto](https://gumroad.com/help/article/149-adding-product)
- [Gumroad — configuração de payouts](https://gumroad.com/help/article/260-your-payout-settings-page)
- [Gumroad — receber pagamentos](https://gumroad.com/help/article/13-getting-paid)
- [Lemon Squeezy — aviso de encerramento e getting started](https://docs.lemonsqueezy.com/guides/getting-started)
- [Lemon Squeezy — ativar loja](https://docs.lemonsqueezy.com/help/getting-started/activate-your-store)

## 1. Criar e validar a conta

- [ ] Criar uma conta Gumroad com um email que consiga confirmar.
- [ ] Escolher se vende como `Individual` ou `Business`, de acordo com a sua situação real.
- [ ] Preencher nome legal completo ou nome legal da empresa.
- [ ] Preencher morada física, país, telefone e demais dados pedidos pelo checkout.
- [ ] Concluir as verificações de identidade/KYC que forem solicitadas. O processador pode pedir data de nascimento, documento de identificação, prova de morada, NIF/identificação fiscal e documentos da empresa, se aplicável.
- [ ] Ativar 2FA e guardar os códigos de recuperação num local seguro.

Estes passos têm de ser feitos por si. Não envie documentos de identificação, dados bancários ou códigos de acesso pelo chat.

## 2. Criar o produto digital

Use estes valores como base:

| Campo | Valor sugerido |
|---|---|
| Nome | Freelancer Income & Invoice Tracker |
| Preço | 8 € |
| Tipo | Compra única / digital download |
| Idioma | Português (Portugal), com instruções PT + EN no ficheiro |
| Ficheiro | `Freelancer_Income_Invoice_Tracker_Rendix.xlsx` |
| Descrição curta | Template Excel para freelancers controlarem faturas, rendimentos mensais e uma percentagem ajustável para reservar para impostos. |
| Reembolso | 7 dias, apenas se essa for a política que realmente configurar no checkout |

- [ ] Carregar o [ficheiro Excel](./Freelancer_Income_Invoice_Tracker_Rendix.xlsx) no produto.
- [ ] Adicionar a imagem Open Graph/preview se a plataforma pedir uma capa. Pode usar `client/public/og-rendix.png`.
- [ ] Explicar que o ficheiro é uma ferramenta de organização: não emite recibos verdes e não substitui aconselhamento contabilístico/fiscal.
- [ ] Definir corretamente a categoria fiscal/tax category e a moeda com base na sua situação e na configuração disponível para Portugal.
- [ ] Ativar a entrega automática do ficheiro depois da compra.
- [ ] Publicar o produto apenas depois de concluir o payout e as definições legais.

## 3. Payouts e dados de recebimento

- [ ] Abrir `Payments Settings`/`Payout settings` no Gumroad.
- [ ] Ligar uma conta bancária elegível em EUR, se essa opção for disponibilizada para o seu país, ou o método de payout apresentado pela plataforma.
- [ ] Confirmar que o titular da conta e os dados legais correspondem ao perfil Gumroad.
- [ ] Rever taxas, calendário de payout, retenções e conversões antes de publicar.
- [ ] Confirmar com um contabilista como deve declarar as vendas e os rendimentos em Portugal.

O Gumroad indica que Portugal aparece na lista de payouts bancários em EUR na documentação consultada, mas a disponibilidade real é decidida no seu processo de configuração/verificação.

## 4. Ligar o checkout aos três botões

Depois de publicar o produto, copie o URL de checkout, não apenas o URL de edição do produto.

- [ ] Enviar-me o URL final do checkout, ou definir `VITE_CHECKOUT_URL` no ambiente de build do website.
- [ ] Publicar uma nova versão do website.
- [ ] Testar os três CTAs: header, depois dos mockups e bloco final.
- [ ] Confirmar que o botão abre o checkout correto numa nova aba.
- [ ] Se mudar de plataforma ou de produto, atualizar o URL antes de voltar a divulgar a página.

Enquanto o URL não estiver definido, os botões ficam intencionalmente em modo de aviso e não apontam para um endereço inventado.

## 5. Privacidade, termos e reembolso

- [ ] Substituir os campos em falta em `/privacidade` pelo seu nome legal, morada, email de contacto e informação aplicável.
- [ ] Completar `/termos` com licença de utilização, limites de cópia/partilha, suporte, entrega e identificação do vendedor.
- [ ] Fazer com que o texto de 7 dias na landing page seja exatamente igual à política do checkout.
- [ ] Confirmar a informação de consumidor, IVA/impostos e faturação com um profissional qualificado.
- [ ] Adicionar um email de suporte real no checkout e nos documentos legais.

## 6. Teste antes de divulgar

- [ ] Fazer um teste com o checkout em modo de teste, quando disponível.
- [ ] Verificar a entrega do `.xlsx` no email/área do cliente.
- [ ] Abrir o ficheiro no Excel e, se for uma promessa de venda, testar também a importação para Google Sheets.
- [ ] Confirmar que o Invoice Log aceita Paid, Pending e Overdue e que o Dashboard recalcula.
- [ ] Confirmar que a proteção não impede a edição dos campos de input.
- [ ] Testar a política de reembolso e o contacto de suporte com a informação efetivamente publicada.
- [ ] Só depois partilhar o link público.

## O que já foi feito no website

- Landing page mobile-first em português de Portugal.
- Hero, três benefícios, quatro mockups de folhas, lista “o que inclui”, FAQ, três CTAs e footer legal.
- SEO base: title, meta description, keywords, Open Graph PNG, Twitter Card, robots e manifest de rotas.
- Copy sem testemunhos falsos nem métricas inventadas.
- Aviso de checkout não configurado, em vez de um link fictício.
