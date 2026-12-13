import { type ReactNode } from "react";
import { ArrowLeft, FileText, LockKeyhole } from "lucide-react";

export function Privacy() {
  return <LegalLayout title="Política de privacidade" eyebrow="informação legal"><p>Esta página é um texto-base para a venda do template Rendix. Antes de publicar, substitua os campos em falta pelos dados do responsável pelo tratamento e reveja o texto com apoio jurídico adequado.</p><h2>Que dados podem ser tratados</h2><p>O checkout escolhido pode tratar dados necessários para processar o pagamento, entregar o ficheiro e responder a pedidos de suporte. O website Rendix, por si só, não pede contas de utilizador nem recolhe dados através de formulários nesta versão.</p><h2>Cookies e métricas</h2><p>Não foram configuradas ferramentas de analytics nesta versão. Se adicionar cookies, pixels ou ferramentas de medição, atualize esta política e o mecanismo de consentimento.</p><h2>Contacto do responsável</h2><p>Substitua este bloco pelo nome legal, morada, email de contacto e demais informação aplicável antes da publicação.</p></LegalLayout>;
}

export function Terms() {
  return <LegalLayout title="Termos de compra" eyebrow="informação legal"><p>Esta página é um texto-base para a venda de um produto digital. Deve ser completada pelo proprietário com a sua identificação legal, condições de utilização, política de reembolso e informação de apoio ao consumidor.</p><h2>Produto</h2><p>O Rendix é um template digital em formato .xlsx para organização de faturas, rendimentos e reserva de impostos. Não emite documentos fiscais, não presta aconselhamento contabilístico e não garante resultados financeiros.</p><h2>Entrega e utilização</h2><p>A entrega do ficheiro é feita pelo checkout selecionado pelo proprietário. A licença de utilização, cópia e partilha deve ser definida nas condições do produto e apresentada no checkout.</p><h2>Reembolsos</h2><p>O texto comercial comunica 7 dias para pedir reembolso. A política efetivamente aplicável é a que estiver configurada no checkout e nos termos finais publicados pelo responsável pela venda.</p></LegalLayout>;
}

function LegalLayout({ title, eyebrow, children }: { title: string; eyebrow: string; children: ReactNode }) {
  return <div className="legal-page"><div className="container legal-container"><a className="legal-back" href="/"><ArrowLeft size={16} /> voltar ao Rendix</a><div className="legal-mark"><span><LockKeyhole size={17} /></span><small>Rendix</small></div><p className="eyebrow">{eyebrow}</p><h1>{title}</h1><div className="legal-content">{children}</div><a className="button button-dark" href="/"><FileText size={16} /> ver produto</a></div></div>;
}
