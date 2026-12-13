import { useState } from "react";
import {
  ArrowDownRight,
  ArrowRight,
  BarChart3,
  Calculator,
  Check,
  ChevronDown,
  Clock3,
  FileSpreadsheet,
  LockKeyhole,
  Menu,
  ShieldCheck,
  Sparkles,
  WalletCards,
  X,
} from "lucide-react";

const CHECKOUT_URL = (import.meta.env.VITE_CHECKOUT_URL ?? "").trim();

function Logo() {
  return (
    <a href="#top" className="brand" aria-label="Rendix — início">
      <span className="brand-mark" aria-hidden="true"><span /></span>
      <span>rendix</span>
    </a>
  );
}

function SheetWindow({ type }: { type: "invoice" | "monthly" | "tax" | "dashboard" }) {
  const content = {
    invoice: {
      name: "Invoice Log",
      note: "Registo de faturas",
      head: ["N.º", "Cliente", "Vencimento", "Valor", "Estado"],
      rows: [
        ["INV-024", "Atelier Norte", "15 mai 26", "1 250 €", "Paid"],
        ["INV-025", "Lumen Studio", "28 mai 26", "680 €", "Pending"],
        ["INV-026", "Rita & Co.", "02 jun 26", "420 €", "Overdue"],
      ],
    },
    monthly: {
      name: "Monthly Income",
      note: "Totais automáticos por mês",
      head: ["Mês", "Atelier Norte", "Lumen Studio", "Total"],
      rows: [
        ["Jan 26", "1 250 €", "680 €", "1 930 €"],
        ["Fev 26", "840 €", "1 100 €", "1 940 €"],
        ["Mar 26", "1 620 €", "420 €", "2 040 €"],
      ],
    },
    tax: {
      name: "Tax Set-Aside",
      note: "Percentagem ajustável",
      head: ["Pagamento", "Recebido", "% reserva", "A reservar"],
      rows: [
        ["INV-024", "1 250 €", "25%", "312,50 €"],
        ["INV-021", "840 €", "25%", "210 €"],
        ["INV-019", "1 100 €", "25%", "275 €"],
      ],
    },
    dashboard: {
      name: "Dashboard",
      note: "Visão rápida do mês",
      head: ["KPI", "Valor", "Leitura"],
      rows: [
        ["Earned", "4 670 €", "Recebido"],
        ["Pending", "1 100 €", "A cobrar"],
        ["Overdue", "420 €", "Rever hoje"],
      ],
    },
  }[type];

  return (
    <div className={`sheet-window sheet-${type}`}>
      <div className="sheet-topbar">
        <div className="sheet-topbar-left"><span className="window-dot dot-coral" /><span className="window-dot dot-yellow" /><span className="window-dot dot-mint" /></div>
        <span className="sheet-file"><FileSpreadsheet size={12} /> rendix_tracker.xlsx</span>
        <span className="sheet-tab">{content.name}</span>
      </div>
      <div className="sheet-heading">
        <div>
          <strong>{content.name}</strong>
          <span>{content.note}</span>
        </div>
        <span className="sheet-badge">EXCEL</span>
      </div>
      <div className="mini-table" role="table" aria-label={content.name}>
        <div className="mini-row mini-head" role="row">
          {content.head.map((item) => <span key={item} role="columnheader">{item}</span>)}
        </div>
        {content.rows.map((row, index) => (
          <div className="mini-row" role="row" key={`${content.name}-${index}`}>
            {row.map((item, itemIndex) => (
              <span key={`${item}-${itemIndex}`} className={item === "Paid" ? "cell-paid" : item === "Pending" ? "cell-pending" : item === "Overdue" ? "cell-overdue" : ""}>{item}</span>
            ))}
          </div>
        ))}
      </div>
      {type === "dashboard" ? (
        <div className="mini-chart" aria-hidden="true"><span /><span /><span /><span /><span /><span /><span /><span /><i /></div>
      ) : (
        <div className="sheet-foot"><span /><span /><span /></div>
      )}
    </div>
  );
}

function BuyButton({ compact = false, onMissing }: { compact?: boolean; onMissing: () => void }) {
  const label = compact ? "Comprar — 8 €" : "Comprar agora — 8 €";
  const handleClick = () => {
    if (CHECKOUT_URL) {
      window.open(CHECKOUT_URL, "_blank", "noopener,noreferrer");
      return;
    }
    onMissing();
  };

  return <button className={`button button-coral ${compact ? "button-compact" : ""}`} onClick={handleClick}>{label}<ArrowRight size={17} /></button>;
}

const benefits = [
  { icon: BarChart3, title: "Veja o dinheiro como ele é", text: "Separe o que já recebeu, o que está pendente e o que precisa de atenção — sem folhas espalhadas." },
  { icon: Calculator, title: "Reserve com uma regra sua", text: "Ajuste a percentagem de reserva para impostos e veja o valor sugerido a partir dos pagamentos recebidos." },
  { icon: Clock3, title: "Menos trabalho no fim do mês", text: "Totais por mês e por cliente já preparados para uma revisão rápida, antes de emitir o próximo recibo." },
];

const inside = [
  "Invoice Log com estado Paid / Pending / Overdue",
  "Monthly Income com totais por mês e por cliente",
  "Tax Set-Aside com percentagem ajustável",
  "Dashboard com KPIs e dois gráficos",
  "Células de fórmula protegidas",
  "Instruções em português (Portugal) e inglês",
  "Dados de exemplo para perceber o fluxo",
  "Compatível com Excel e importação para Google Sheets",
];

export default function Home() {
  const [menuOpen, setMenuOpen] = useState(false);
  const [checkoutNotice, setCheckoutNotice] = useState(false);

  const closeMenu = () => setMenuOpen(false);
  const showMissingCheckout = () => {
    setCheckoutNotice(true);
    window.setTimeout(() => setCheckoutNotice(false), 7000);
  };

  return (
    <div className="site-shell" id="top">
      <header className="site-header">
        <div className="container header-inner">
          <Logo />
          <button className="menu-toggle" aria-label={menuOpen ? "Fechar menu" : "Abrir menu"} aria-expanded={menuOpen} onClick={() => setMenuOpen(!menuOpen)}>{menuOpen ? <X size={20} /> : <Menu size={20} />}</button>
          <nav className={`site-nav ${menuOpen ? "site-nav-open" : ""}`} aria-label="Navegação principal">
            <a href="#produto" onClick={closeMenu}>Produto</a>
            <a href="#inclui" onClick={closeMenu}>O que inclui</a>
            <a href="#faq" onClick={closeMenu}>FAQ</a>
            <BuyButton compact onMissing={showMissingCheckout} />
          </nav>
        </div>
      </header>

      <main>
        <section className="hero container">
          <div className="hero-copy">
            <div className="eyebrow"><Sparkles size={14} /> feito para freelancers em Portugal</div>
            <h1>Faturas em dia.<br /><em>Impostos sem surpresas.</em></h1>
            <p className="hero-lede">Um tracker Excel claro para saber o que recebeu, o que falta cobrar e quanto faz sentido reservar — sem criar mais uma tarefa administrativa.</p>
            <div className="hero-actions">
              <BuyButton onMissing={showMissingCheckout} />
              <a className="text-link" href="#produto">Ver o template <ArrowDownRight size={16} /></a>
            </div>
            <div className="hero-proof"><span><Check size={15} /> .xlsx editável</span><span><Check size={15} /> PT-PT + EN</span><span><Check size={15} /> sem subscrição</span></div>
          </div>
          <div className="hero-visual" aria-label="Pré-visualização do Dashboard do template">
            <div className="visual-note note-top"><span className="note-line" /> fórmulas prontas a usar</div>
            <div className="hero-sheet"><SheetWindow type="dashboard" /></div>
            <div className="visual-note note-bottom"><span className="mini-avatar">€</span><span>Exemplo visual<br /><b>não são resultados prometidos</b></span></div>
          </div>
        </section>

        <section className="trust-strip">
          <div className="container trust-inner"><span>ORGANIZAR</span><i /><span>RECEBER</span><i /><span>RESERVAR</span><i /><span>DECIDIR</span></div>
        </section>

        <section className="section section-benefits" id="produto">
          <div className="container">
            <div className="section-intro split-intro"><div><p className="eyebrow">uma folha de cálculo, uma visão mais tranquila</p><h2>O seu trabalho merece números fáceis de ler.</h2></div><p>O Rendix foi pensado para quem trabalha por conta própria e quer uma fotografia simples da atividade — sem software pesado, sem dashboards que demoram a aprender.</p></div>
            <div className="benefit-grid">{benefits.map(({ icon: Icon, title, text }, index) => <article className="benefit-card" key={title}><span className="benefit-number">0{index + 1}</span><Icon size={25} strokeWidth={1.6} /><h3>{title}</h3><p>{text}</p></article>)}</div>
          </div>
        </section>

        <section className="section section-mockups" id="inclui">
          <div className="container">
            <div className="section-intro centered-intro"><p className="eyebrow">o ficheiro por dentro</p><h2>Quatro folhas. Uma rotina mais leve.</h2><p>Abra, adapte os seus clientes e comece a registar. Os exemplos abaixo são apenas uma demonstração do layout e do fluxo.</p></div>
            <div className="mockup-grid"><SheetWindow type="invoice" /><SheetWindow type="monthly" /><SheetWindow type="tax" /><SheetWindow type="dashboard" /></div>
            <div className="center-cta"><BuyButton onMissing={showMissingCheckout} /></div>
          </div>
        </section>

        <section className="section section-inside">
          <div className="container inside-grid">
            <div className="inside-copy"><p className="eyebrow">feito para abrir e entender</p><h2>Tudo o que precisa para sair do caos das folhas soltas.</h2><p>As fórmulas ficam protegidas onde devem ficar; os campos de trabalho continuam fáceis de editar. Comece pelos dados de exemplo e substitua-os pelos seus.</p><div className="inside-mini-note"><LockKeyhole size={18} /><span><b>Fórmulas protegidas.</b><br />Os cálculos não ficam vulneráveis a cliques acidentais.</span></div></div>
            <div className="inside-list">{inside.map((item) => <div className="inside-item" key={item}><span><Check size={15} /></span><p>{item}</p></div>)}</div>
          </div>
        </section>

        <section className="section section-process">
          <div className="container process-wrap"><div className="process-heading"><p className="eyebrow">comece em poucos minutos</p><h2>Uma rotina pequena que evita grandes esquecimentos.</h2></div><div className="process-list"><div className="process-item"><span>01</span><div><h3>Registe a fatura</h3><p>Número, cliente, datas, valor e estado num só lugar.</p></div></div><div className="process-item"><span>02</span><div><h3>Marque o que entrou</h3><p>O Dashboard mostra o que já foi pago e o que ainda está pendente.</p></div></div><div className="process-item"><span>03</span><div><h3>Reserve a sua percentagem</h3><p>Ajuste a regra na folha Tax Set-Aside e use-a como referência.</p></div></div></div></div>
        </section>

        <section className="section section-faq" id="faq">
          <div className="container faq-wrap"><div><p className="eyebrow">perguntas frequentes</p><h2>Sem letras pequenas desnecessárias.</h2><p className="faq-intro">Se tiver uma dúvida que não aparece aqui, escreva-nos depois de configurar o seu canal de suporte.</p></div><div className="faq-list">
            <details><summary>É um ficheiro Excel ou uma aplicação? <ChevronDown size={18} /></summary><p>É um ficheiro .xlsx editável. Não precisa de instalar uma aplicação nova; pode usar Excel e, em muitos casos, importar o ficheiro para Google Sheets.</p></details>
            <details><summary>Serve para emitir recibos verdes? <ChevronDown size={18} /></summary><p>Não. O Rendix é um tracker de organização e acompanhamento. Não substitui a emissão legal de faturas/recibos nem aconselhamento contabilístico.</p></details>
            <details><summary>Como recebo o ficheiro depois da compra? <ChevronDown size={18} /></summary><p>A entrega automática depende do checkout escolhido. Depois de criar a sua conta Gumroad (ou outra plataforma digital disponível), carregue o .xlsx e ligue o URL aos botões desta página.</p></details>
            <details><summary>Posso definir outra percentagem de reserva? <ChevronDown size={18} /></summary><p>Sim. A percentagem da folha Tax Set-Aside é ajustável. Escolha a sua regra com base na sua situação e confirme decisões fiscais com um profissional.</p></details>
            <details><summary>Existe reembolso? <ChevronDown size={18} /></summary><p>A página está preparada para comunicar 7 dias para pedir reembolso. Antes de publicar, configure essa política no Lemon Squeezy ou Gumroad para que o texto corresponda às condições reais da venda.</p></details>
          </div></div>
        </section>

        <section className="cta-section">
          <div className="container cta-card"><div><p className="eyebrow">um ficheiro para hoje</p><h2>Troque a incerteza por uma folha que fala claro.</h2><p>Compra única. Download digital. Sem subscrição.</p></div><div className="cta-side"><strong>8 €</strong><BuyButton onMissing={showMissingCheckout} /><small><ShieldCheck size={14} /> 7 dias para pedir reembolso<br /><span>Configure a política no checkout antes de publicar.</span></small></div></div>
        </section>

        <section className={`checkout-notice ${checkoutNotice ? "checkout-notice-visible" : ""}`} role="status" aria-live="polite"><WalletCards size={20} /><div><strong>Checkout ainda não ligado</strong><p>Defina <code>VITE_CHECKOUT_URL</code> com o URL do seu produto no Gumroad (ou outro checkout escolhido) e publique novamente.</p></div><button aria-label="Fechar aviso" onClick={() => setCheckoutNotice(false)}><X size={17} /></button></section>
      </main>

      <footer className="site-footer"><div className="container footer-top"><div><Logo /><p>Uma folha de cálculo simples para freelancers trabalharem com mais clareza.</p></div><div className="footer-links"><a href="#produto">Produto</a><a href="#inclui">O que inclui</a><a href="#faq">FAQ</a><a href="/privacidade">Privacidade</a><a href="/termos">Termos</a></div><div className="footer-buy"><span>Pronto para organizar?</span><BuyButton compact onMissing={showMissingCheckout} /></div></div><div className="container footer-bottom"><span>© 2026 Rendix. Template digital independente.</span><span>Feito para profissionais independentes em Portugal.</span></div></footer>
    </div>
  );
}
