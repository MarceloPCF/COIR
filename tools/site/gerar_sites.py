# ruff: noqa: E501  (modelos HTML em linhas longas)
"""Gera o site/index.html do site (o visual do site da v2, marinho e verde, com o texto da v3; escolha
do usuário de 26/10/2026). Uso: uv run python tools/site/gerar_sites.py

Os links para o manual e para a página da v2 usam o endereço da pasta (o mesmo da canônica de cada
uma), nunca ``.../index.html``. A política de segurança (CSP, no <meta>: o GitHub Pages não manda
cabeçalhos) só libera o script desta página, pelo hash, as duas conexões externas que ele faz e o
quadro do vídeo do YouTube (``youtube-nocookie``), que só é criado quando a pessoa clica em Assistir:
até lá a página mostra a capa do vídeo guardada no site, sem nada do YouTube.

Os depoimentos vêm de ``tools/site/depoimentos.json`` (só com autorização expressa de quem escreveu;
ver o campo ``como_usar`` do arquivo). Com a lista vazia, a seção e o link do menu ficam de fora.
"""

import base64
import hashlib
import html
import json
import re
import sys
from dataclasses import dataclass
from datetime import date
from html.parser import HTMLParser
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
V2 = REPO / "tools" / "site" / "site-v2.html"
DEPOIMENTOS = REPO / "tools" / "site" / "depoimentos.json"
GH = "https://github.com/MarceloPCF/COIR"

# Vídeo de apresentação: o tutorial "primeiros passos" do canal @coirapp. A capa é a do próprio vídeo
# (tela de abertura, 960x540), guardada em docs/site/imagens para não carregar nada do YouTube antes
# do clique.
VIDEO_ID = "tlrtnb-JXs4"
VIDEO_TITULO = "Primeiros passos com o COIR: do download à DARF e à declaração anual"
VIDEO_DURACAO = ("2:34", "2 min 34 s")
VIDEO_CAPA = "video-primeiros-passos.jpg"

# ------------------------------------------------------------------ conteúdo comum (v3)
RESUMO = (
    "O imposto de renda da bolsa calculado no seu computador: importa as notas de "
    "corretagem e as planilhas da B3, calcula o preço médio, apura o IR de cada mês, prepara "
    "a DARF e as fichas da declaração anual. Gratuito, e seu CPF e seus valores não saem do computador."
)

PASSOS = [
    (
        "Baixe e extraia",
        "Use o botão <strong>Baixar para Windows</strong>, extraia o .zip numa pasta e "
        "dê dois cliques em <code>COIR.exe</code>. Não é preciso instalar Python, Excel nem outro programa.",
        "Se o Windows avisar que o programa não é reconhecido, clique em “Mais informações” e "
        "“Executar assim mesmo”: o aviso aparece porque o programa ainda não tem assinatura digital paga.",
    ),
    (
        "Escolha a pasta dos seus dados",
        "Na primeira vez, o COIR pergunta onde guardar os dados e o "
        "nome do titular. Use uma pasta fora da pasta do programa: assim, para atualizar, basta trocar a "
        "pasta do programa.",
        "",
    ),
    (
        "Importe as notas e as planilhas da B3",
        "Arraste os PDFs das notas de corretagem (padrão "
        "SINACOR) e as planilhas da Área do Investidor da B3. Cada nota é conferida com o resumo dela; "
        "divergência é avisada, nunca ignorada.",
        "Testado com XP, Clear, Rico, BTG, Necton e Ágora (BB e Inter, por enquanto, na Bovespa), inclusive as notas em PDF com senha que "
        "chegam por e-mail. Se a sua corretora não for lida, a tela "
        '<a href="#corretora">Suporte</a> manda a nota sem os seus dados pessoais.',
    ),
    (
        "Confira, pague e declare",
        "Veja o imposto de cada mês com a memória de cálculo. O COIR mostra código, vencimento, valor, "
        "multa e juros da DARF; com esses dados, você emite o documento no Sicalc, da Receita, e paga. "
        "Na época da declaração, as fichas estão prontas para copiar.",
        "",
    ),
]

MERCADOS = [
    ("Ações, ETF, BDR e units", "Operações comuns e day trade"),
    ("Opções", "Compra, lançamento, exercício e vencimento"),
    ("Futuros e termo", "Minicontratos, commodities e termo"),
    ("FII e Fiagro", "Ganho na venda e rendimentos"),
]

RECURSOS = [
    "Seus dados ficam com você: tudo roda no seu computador, e a consulta à B3, só com os códigos dos ativos, depende da sua autorização.",
    "Senha opcional para abrir o programa: com ela, o banco e os backups ficam criptografados.",
    "Preço médio por titular, somando todas as corretoras, com eventos corporativos "
    "(desdobramento, bonificação, incorporação, cisão).",
    "Comum, day trade e FII apurados à parte, com isenção de R$ 20 mil, prejuízo a compensar, "
    "IRRF e DARF com mínimo de R$ 10.",
    "Proventos (dividendos, JCP, reembolsos de aluguel e o carnê-leão do dividendo de BDR) e a declaração anual na ordem do programa, desde o exercício 2018.",
    "Um evento corporativo que falta tira só aquele ativo do cálculo, com DARF provisória nos meses "
    "afetados; o restante da apuração continua.",
    "Um sino no topo da janela junta as pendências de todos os anos: DARF em atraso, nota "
    "rejeitada, evento para conferir e avisos da apuração.",
    "Desdobramentos, grupamentos e bonificações com custo publicado entram sozinhos; o que "
    "depende de você (subscrição, oferta, incorporação) fica numa lista para conferir.",
    "Reprocessa notas já importadas quando a corretora corrige uma nota, com backup e a versão "
    "anterior guardada; corretora ainda sem perfil é lida pelos layouts padrão, com aviso.",
    "Todo valor mostra as operações e a regra aplicada, com a norma da Receita, e o botão "
    "<strong>Como faço?</strong> abre o manual ao lado de cada tela.",
    "Resultado de cada ativo por mês e por ano, ganhos e perdas, resumo do mês e etiquetas para "
    "separar as suas estratégias.",
    "Relatórios em Excel, CSV e PDF sem precisar do Excel instalado.",
]

HISTORIA = [
    ("2017", "Primeira versão, em planilhas Excel, com operações do mercado à vista."),
    ("2021", "Extração automática das notas de corretagem com Python."),
    ("2022", "Controles de futuros, commodities e opções."),
    ("2026", "Versão 3: programa próprio, sem Excel, com apuração, DARF e declaração anual."),
]

TELAS = [
    ("Painel", "A DARF da vez, as pendências de todos os anos e o resultado mês a mês."),
    (
        "Importar",
        "Notas em PDF (também com senha) e planilhas da B3, com conferência de cada nota.",
    ),
    ("Notas e operações", "A nota ao lado do original e o livro de operações com filtros."),
    ("Simulação", "O efeito no imposto de vendas e compras antes de operar, sem gravar nada."),
    ("Apuração mensal", "Resultado por categoria e por ativo, com a memória de cálculo do mês."),
    ("DARF", "Vencimento em dia útil, multa e juros por atraso e o registro do pagamento."),
    ("Proventos", "Dividendos, JCP e reembolsos, com a data do crédito do JCP."),
    ("Declaração anual", "Fichas de renda variável, bens e direitos e rendimentos para copiar."),
    ("Carteira e preço médio", "A posição em qualquer data e a evolução do preço médio."),
    (
        "Eventos corporativos",
        "Os eventos da B3 que atingem a sua posição, em abas: a conferir, "
        "lançados, subscrições, transferências, conversões e ofertas.",
    ),
    ("Opções e futuros", "O ciclo de cada série e os ajustes de cada contrato."),
    ("Conciliação com a B3", "A posição calculada comparada com a da B3."),
    ("Relatórios", "Exportação em Excel, CSV e PDF."),
    (
        "Suporte",
        "Manda uma nota que o COIR não lê, com os seus dados trocados e tarjados, ou o registro "
        "de um erro, sem dados pessoais.",
    ),
]

# capturas do banco de demonstração (tools/capturas.py), tema claro
IMAGENS = [
    ("tela-painel.jpg", "Painel do ano com o banco de demonstração", "Painel"),
    ("tela-apuracao.jpg", "Apuração mensal por categoria", "Apuração mensal"),
    ("tela-resultados.jpg", "Resultado de cada ativo, mês a mês", "Resultados"),
    ("tela-darf.jpg", "DARFs do ano, pagas e em aberto", "DARF"),
    ("tela-carteira.jpg", "Carteira e preço médio", "Carteira e preço médio"),
    ("tela-declaracao.jpg", "Fichas da declaração anual", "Declaração anual"),
    ("tela-notas.jpg", "Notas de corretagem importadas", "Notas"),
    ("tela-suporte.jpg", "Dados para ocultar antes de enviar uma nota", "Suporte"),
]

DUVIDAS = [
    ("O COIR é gratuito?", "Sim. É software livre, com licença AGPL-3.0."),
    (
        "O que preciso ter instalado?",
        "Nada: só o Windows 10 ou 11. Basta extrair o .zip e abrir o <code>COIR.exe</code>.",
    ),
    (
        "Meus dados saem do computador?",
        "Notas, planilhas e o banco ficam numa pasta sua. CPF, conta, quantidades e valores não "
        "saem do computador. O COIR usa a internet para verificar tabelas e versão nova do "
        "programa, quando você pede ou liga essa opção, e para consultar eventos e proventos na "
        "B3, só com a sua autorização: vão os códigos das empresas e dos fundos das suas notas. Se "
        "quiser, crie uma senha para abrir o COIR: o banco e os backups ficam criptografados.",
    ),
    (
        "Como atualizo para uma versão nova?",
        "Baixe o .zip novo e troque a pasta do programa. Os dados "
        "continuam na pasta deles; na primeira abertura o COIR faz um backup do banco e o atualiza.",
    ),
    (
        "Usei a versão 2 (planilha). Por que alguns números mudaram?",
        "A versão 3 corrige pontos da "
        "versão 2: isenção pela soma das vendas, saldo de IRRF transportado entre os meses, DARF com "
        "mínimo de R$ 10 e vencimento em dia útil, FII separado e eventos corporativos no preço médio. "
        'As <a href="{R}novidades.html">notas da versão</a> explicam cada caso.',
    ),
    (
        "As notas chegam por e-mail com senha. O COIR lê?",
        "Lê. O COIR tenta sozinho o começo do CPF dos titulares cadastrados, que é a senha "
        "comum dessas notas. Se for outra, digite-a no campo <strong>Senha dos PDFs</strong> da tela "
        "Importar: ela vale para o lote e não é gravada.",
    ),
    (
        "A minha corretora não foi lida. Como mando a nota sem expor os meus dados?",
        "Pela tela <strong>Suporte</strong> do COIR. Você informa o que aparece nas suas notas "
        "(nome, CPF, conta, endereço, telefone) e o COIR grava uma cópia com esses dados trocados "
        "por fictícios, e as imagens das páginas com tarja preta por cima. A cópia só sai se nada "
        "pessoal sobrar. Você confere as imagens, e o botão abre o seu e-mail com a mensagem "
        "pronta; você anexa o .zip e envia. As operações (ativos, datas e valores) continuam "
        "visíveis, porque é delas que a leitura depende.",
    ),
    (
        "O COIR substitui um contador?",
        "Não. Ele faz as contas e mostra de onde vem cada valor, mas "
        "confira sempre antes de pagar uma DARF ou entregar a declaração. As "
        '<a href="{R}fontes.html">fontes fiscais</a> usadas estão listadas.',
    ),
]

EMAIL_SUPORTE = "suporte.coir@gmail.com"


# ------------------------------------------------------------------ serviço dos formulários
@dataclass(frozen=True)
class Servico:
    """Quem recebe os formulários: o endereço, o que a CSP libera, os textos e o jeito de enviar."""

    endereco: str
    origens: str  # para connect-src e form-action
    envio: str  # privacidade, no formulário de avisos: por onde passa
    recebe: str  # privacidade, nos outros dois: por onde passa e o que recebe
    resposta_do_google: bool = False


FORMSPREE = Servico(
    endereco="https://formspree.io/f/mdeeenqe",
    origens="https://formspree.io",
    envio="O envio passa pelo Formspree, serviço externo com estrutura nos Estados Unidos.",
    recebe="O envio passa pelo Formspree, um serviço externo com estrutura nos Estados Unidos, que "
    "recebe o que você digitar e, como qualquer site, vê o seu endereço de internet.",
)


def google(endereco: str) -> Servico:
    """O script da conta do suporte (tools/site/formulario). O Google responde por um segundo
    domínio (redirecionamento), que também precisa estar na CSP."""
    if not re.fullmatch(r"https://script\.google\.com/macros/s/[\w-]+/exec", endereco):
        raise SystemExit(
            f"Endereço do formulário fora do formato .../macros/s/<código>/exec: {endereco}"
        )
    return Servico(
        endereco=endereco,
        origens="https://script.google.com https://script.googleusercontent.com",
        envio="O envio passa pelo Google, o mesmo serviço do nosso e-mail, com estrutura fora do "
        "Brasil, e fica guardado numa planilha da conta do suporte.",
        recebe="O envio passa pelo Google, o mesmo serviço do nosso e-mail, com estrutura fora do "
        "Brasil, que recebe o que você digitar e, como qualquer site, vê o seu endereço de internet. A "
        "mensagem fica guardada na caixa de e-mail e numa planilha da conta do suporte.",
        resposta_do_google=True,
    )


# Para trocar o Formspree pelo script do Google, ponha aqui o endereço .../exec da publicação e gere a
# página de novo (passo a passo em tools/site/formulario/LEIAME.md). Vazio: continua no Formspree.
FORMULARIO_GOOGLE = "https://script.google.com/macros/s/AKfycbykONzON-oV89CsidglxGpV24X1wWQEtArH_u-3yENWfykYVHqpio2cqQWR2LzZXU4k_w/exec"
SERVICO = google(FORMULARIO_GOOGLE) if FORMULARIO_GOOGLE else FORMSPREE

CONTATO_TEXTO = (
    "Quer saber quando sair uma versão nova? Deixe o seu e-mail. É opcional: o download não depende "
    "disso. O programa também pode avisar, se você ligar essa opção na tela Atualizações."
)
LGPD = (  # {ENVIO}: Servico.envio
    f"Ao enviar, você aceita receber, de {EMAIL_SUPORTE}, e-mails só sobre versões novas do COIR. "
    "Para sair, responda SAIR a qualquer aviso. Para apagar o seu endereço do cadastro, peça por "
    "esse mesmo e-mail. O seu endereço não é vendido, publicado nem usado para outra coisa. "
    "{ENVIO}"
)
PERFIL = "@coirapp"  # o mesmo nome no Instagram e no YouTube
INSTAGRAM = "https://www.instagram.com/coirapp/"
YOUTUBE = "https://www.youtube.com/@coirapp"
# (caso de quem visita, caminho no programa)
SUPORTE_CAMINHOS = (
    (
        "O COIR não leu a nota:",
        "na tela <strong>Importar</strong>, abra o detalhe das notas não lidas e use <strong>Preparar "
        "esqueleto para o suporte</strong>. Vão só os rótulos da nota: os números viram 9 e as outras "
        "palavras viram x.",
    ),
    (
        "Leu errado:",
        "na tela <strong>Suporte</strong>, use <strong>Enviar notas para suporte</strong>. O COIR "
        "troca os seus dados por fictícios e cobre-os com tarja nas imagens. As operações continuam à "
        "mostra.",
    ),
    (
        "Erro numa tela:",
        "na tela <strong>Suporte</strong>, use <strong>Enviar o registro ao suporte</strong>. Ele não "
        "tem CPF, nome, conta nem valores exatos.",
    ),
)
SUPORTE_TEXTO = (
    "Em todos os casos, você confere, anexa e envia para "
    f'<a href="mailto:{EMAIL_SUPORTE}">{EMAIL_SUPORTE}</a>: nada sai sozinho '
    '(<a href="docs/manual/telas/suporte.html">veja como no manual</a>).'
)
PEDIDO_TEXTO = (
    "Prefere só avisar? Conte aqui qual é a corretora e o que o COIR mostrou, sem a nota e sem nome, "
    "CPF ou conta."
)
MENSAGEM_TEXTO = (
    "Dúvida, sugestão, elogio ou crítica: escreva aqui. Uma ferramenta de inteligência artificial "
    "ajuda a organizar as mensagens, mas quem lê e responde é uma pessoa. Se quiser resposta, deixe "
    "o seu e-mail."
)
MENSAGEM_PRIVACIDADE = (
    "<strong>Não escreva na mensagem</strong> nome completo, CPF, número de conta, senha nem valores "
    "da sua carteira, e não cole trechos de notas. Para mandar uma nota que o COIR não leu, "
    '<a href="#corretora">veja o caminho no programa</a>.'
)
MENSAGEM_LGPD = (  # {RECEBE}: Servico.recebe
    "{RECEBE} Antes de a ferramenta de "
    "inteligência artificial ler a mensagem, um filtro automático esconde CPF, telefone, e-mail e "
    "conta com dígito, mas ele pode falhar: não escreva esses dados na mensagem. O seu e-mail serve "
    "só para a resposta e não é publicado. Para saber o que guardamos ou pedir para apagar, escreva "
    f'para <a href="mailto:{EMAIL_SUPORTE}">{EMAIL_SUPORTE}</a>.'
)
ASSUNTOS = ("Dúvida", "Sugestão", "Elogio ou depoimento", "Problema no programa", "Outro")
AUTORIZA = (
    "Autorizo publicar esta mensagem no site do COIR com o nome que escrevi acima (sem nome, sai como "
    '"usuário do COIR"). O e-mail nunca é publicado. Posso pedir a retirada quando quiser, escrevendo '
    f"para {EMAIL_SUPORTE}."
)

# ------------------------------------------------------------------ depoimentos
MEIOS_DE_AUTORIZACAO = ("formulário", "e-mail")
# CPF, CNPJ, telefone, conta: oito dígitos ou mais, seguidos ou separados por ponto, traço ou espaço
RE_DOCUMENTO = re.compile(r"\d(?:[\s.\-/()]*\d){7,}")


def _data(valor: object, onde: str) -> date:
    try:
        return date.fromisoformat(str(valor))
    except ValueError:
        raise SystemExit(
            f"depoimentos.json, {onde}: data AAAA-MM-DD inválida ({valor!r})"
        ) from None


def depoimentos(caminho: Path = DEPOIMENTOS) -> list[dict[str, str]]:
    """Depoimentos autorizados, conferidos: texto e autor, autorização com data e meio, sem e-mail
    nem CPF. Qualquer falta para a geração (nada é publicado pela metade)."""
    saida: list[dict[str, str]] = []
    for i, d in enumerate(json.loads(caminho.read_text(encoding="utf-8"))["depoimentos"], 1):
        onde = f"depoimento {i}"
        if not isinstance(d, dict):
            raise SystemExit(f"depoimentos.json, {onde}: cada depoimento é um objeto {{...}}")
        texto, autor = str(d.get("texto", "")).strip(), str(d.get("autor", "")).strip()
        contexto = str(d.get("contexto", "")).strip()
        if not texto or not autor:
            raise SystemExit(f"depoimentos.json, {onde}: falta o texto ou o autor")
        if len(autor) > 40:
            raise SystemExit(
                f"depoimentos.json, {onde}: autor longo demais (use nome curto ou iniciais)"
            )
        for campo in (texto, autor, contexto):
            if "@" in campo or RE_DOCUMENTO.search(campo):
                raise SystemExit(
                    f"depoimentos.json, {onde}: e-mail, CPF, telefone ou conta no texto publicado"
                )
        autorizacao = d.get("autorizacao") or {}
        if autorizacao.get("meio") not in MEIOS_DE_AUTORIZACAO:
            raise SystemExit(
                f"depoimentos.json, {onde}: sem autorização expressa "
                f"(autorizacao.meio: {' ou '.join(MEIOS_DE_AUTORIZACAO)})"
            )
        escrito = _data(d.get("data"), onde)
        if _data(autorizacao.get("data"), onde + ", autorização") < escrito:
            raise SystemExit(f"depoimentos.json, {onde}: autorização anterior ao texto")
        saida.append({"texto": texto, "autor": autor, "contexto": contexto})
    return saida


def secao_depoimentos(lista: list[dict[str, str]]) -> str:
    if not lista:
        return ""
    itens = "\n".join(
        f"      <li><blockquote>{html.escape(d['texto'])}</blockquote>"
        f'<p class="autor">{html.escape(d["autor"])}'
        + (f", {html.escape(d['contexto'])}" if d["contexto"] else "")
        + "</p></li>"
        for d in lista
    )
    return f"""
<section id="depoimentos">
  <div class="wrap">
    <h2>Quem usa o COIR</h2>
    <p class="intro">Mensagens publicadas com a autorização de quem escreveu.</p>
    <ul class="depoimentos">
{itens}
    </ul>
    <p class="pequeno">Quer deixar o seu? Use o formulário abaixo e marque a autorização.</p>
  </div>
</section>
"""


SCRIPT_FORMS = """
  // Endereço do formulário de avisos (serviço externo que aceita POST com resposta JSON,
  // como o Formspree: https://formspree.io/f/<código>). Vazio: o formulário fica "em breve".
  // O mesmo endereço recebe os avisos e os pedidos de corretora (o assunto separa os dois).
  var FORM_AVISOS = '@@ENDERECO@@';
  var PRAZO_MS = @@PRAZO@@;  // sem resposta nesse tempo, o envio é dado como perdido
  var FALHOU = 'Não foi possível enviar agora. Tente mais tarde ou escreva para suporte.coir@gmail.com.';
  // A resposta de erro do Formspree (JSON): { errors: [{ code, field, message }] }; 429 = muitos
  // envios seguidos (o limite é de 20 por minuto).
  function mensagemDeErro(status, corpo) {
    if (status === 429) return 'Muitos envios seguidos. Espere um minuto e tente de novo.';
    var erros = (corpo && corpo.errors) || [];
    for (var i = 0; i < erros.length; i++) {
      if (erros[i].code === 'TYPE_EMAIL') return 'Confira o e-mail: ele parece incompleto ou com erro de digitação.';
      if (/^REQUIRED_FIELD/.test(erros[i].code || '')) return 'Preencha os campos obrigatórios.';
    }
    return FALHOU;
  }
@@FUNCAO@@  function ligar(idForm, idSituacao, pronto) {
    var form = document.getElementById(idForm);
    var situacao = document.getElementById(idSituacao);
    if (!form) return;
    if (!FORM_AVISOS) {
      Array.prototype.forEach.call(form.elements, function (e) { e.disabled = true; });
      situacao.textContent = 'Em breve.';
      return;
    }
    form.action = FORM_AVISOS;
    var botao = form.querySelector('button[type=submit]');
    var enviando = false;
    var obrigatorios = Array.prototype.filter.call(form.elements, function (e) { return e.required; });
    obrigatorios.forEach(function (e) {
      e.addEventListener('input', function () { e.setCustomValidity(''); });
    });
    form.addEventListener('submit', function (ev) {
      if (!window.fetch) return;
      ev.preventDefault();
      if (enviando) return;  // clique duplo: um envio só
      // campo obrigatório só com espaços passa no "required" do navegador
      var vazio = obrigatorios.filter(function (e) { return !String(e.value).trim(); })[0];
      if (vazio) {
        vazio.setCustomValidity('Preencha este campo.');
        vazio.reportValidity();
        return;
      }
      enviando = true;
      if (botao) botao.disabled = true;
      situacao.textContent = 'Enviando...';
      var controle = window.AbortController ? new AbortController() : null;
      var relogio = controle ? setTimeout(function () { controle.abort(); }, PRAZO_MS) : null;
      fetch(FORM_AVISOS, { method: 'POST', body: @@CORPO@@,
                           headers: { 'Accept': 'application/json' },
                           signal: controle ? controle.signal : undefined })@@LER@@
        .then(function (r) {
          if (r.ok) {
            form.reset();
            situacao.textContent = pronto;
            return;
          }
          return r.json().catch(function () { return null; }).then(function (corpo) {
            situacao.textContent = mensagemDeErro(r.status, corpo);
          });
        })
        .catch(function (erro) {
          situacao.textContent = erro && erro.name === 'AbortError'
            ? 'O envio demorou demais e talvez não tenha chegado. Confira a conexão e tente de novo.' : FALHOU;
        })
        .then(function () {
          if (relogio) clearTimeout(relogio);
          enviando = false;
          if (botao) botao.disabled = false;
        });
    });
  }
  ligar('form-avisos', 'avisos-situacao',
    'Pronto! Os avisos virão de suporte.coir@gmail.com. Para sair, responda SAIR a qualquer um deles.');
  ligar('form-pedido', 'pedido-situacao',
    'Pedido enviado. Obrigado! Se deixou o e-mail e faltar alguma informação, o contato virá de suporte.coir@gmail.com.');
  ligar('form-mensagem', 'mensagem-situacao',
    'Mensagem enviada. Obrigado! Se houver resposta, ela virá de suporte.coir@gmail.com. Veja também a caixa de spam.');
  // Vídeo: a capa é do site; o quadro do YouTube (sem cookies) só é criado no clique. Sem script,
  // o link abre o vídeo no YouTube.
  var capa = document.getElementById('video-capa');
  if (capa) {
    capa.addEventListener('click', function (ev) {
      ev.preventDefault();
      var quadro = document.createElement('iframe');
      quadro.src = 'https://www.youtube-nocookie.com/embed/' + capa.getAttribute('data-video') + '?autoplay=1&rel=0';
      quadro.title = capa.getAttribute('data-titulo');
      quadro.allow = 'autoplay; encrypted-media; picture-in-picture; fullscreen';
      quadro.allowFullscreen = true;
      quadro.referrerPolicy = 'strict-origin-when-cross-origin';
      capa.parentNode.replaceChild(quadro, capa);
      quadro.focus();
    });
  }
  // Botão "Baixar": aponta direto para o zip da última versão (sem passar pela página do GitHub).
  var botao = document.getElementById('baixar');
  var versao = document.getElementById('versao');
  if (window.fetch) {
    fetch('https://api.github.com/repos/MarceloPCF/COIR/releases/latest', { headers: { 'Accept': 'application/vnd.github+json' } })
      .then(function (r) { return r.ok ? r.json() : Promise.reject(); })
      .then(function (rel) {
        var zip = (rel.assets || []).filter(function (a) { return /^COIR-.*-windows\\.zip$/i.test(a.name); })[0];
        // só troca o link por um download das Releases deste repositório
        if (!zip || !/^https:\\/\\/github\\.com\\/MarceloPCF\\/COIR\\/releases\\/download\\//.test(zip.browser_download_url)) { return; }
        botao.href = zip.browser_download_url;
        var mb = (zip.size / 1048576).toFixed(0);
        var num = (rel.tag_name || '').replace(/^v/i, '');
        versao.textContent = 'Versão ' + num + ', arquivo .zip de ' + mb + ' MB. Gratuito, para Windows 10 ou 11.';
      })
      .catch(function () {});
  }
"""

# O Apps Script responde sempre com 200 (até na falha, às vezes com uma página HTML): quem diz se
# deu certo é o "ok" do JSON. A resposta é convertida para o formato que o resto do script já lê.
FUNCAO_GOOGLE = """  function lerDoGoogle(r) {
    return r.json().catch(function () { return null; }).then(function (corpo) {
      var codigo = corpo && corpo.errors && corpo.errors[0] && corpo.errors[0].code;
      return { ok: !!(r.ok && corpo && corpo.ok === true), status: codigo === 'LIMITE' ? 429 : r.status,
               json: function () { return Promise.resolve(corpo); } };
    });
  }
"""


def script_forms(servico: Servico) -> str:
    """O script dos formulários para o serviço. No Google o corpo vai como formulário comum
    (URLSearchParams), que o script lê em ``e.parameter`` e o navegador envia sem consulta prévia."""
    g = servico.resposta_do_google
    trocas = {
        "ENDERECO": servico.endereco,
        "PRAZO": "30000" if g else "20000",  # o script do Google espera até 15 s na fila
        "FUNCAO": FUNCAO_GOOGLE if g else "",
        "CORPO": "new URLSearchParams(new FormData(form))" if g else "new FormData(form)",
        "LER": "\n        .then(lerDoGoogle)" if g else "",
    }
    return re.sub(r"@@(\w+)@@", lambda m: trocas[m[1]], SCRIPT_FORMS)


SIMBOLO = (
    '<svg class="simbolo" viewBox="0 0 200 200" role="img" aria-label="Símbolo do COIR"><defs>'
    '<linearGradient id="g" x1="0" y1="0" x2="1" y2="0.35"><stop offset="0" stop-color="#050F2A"/>'
    '<stop offset="0.55" stop-color="#0E3A78"/><stop offset="1" stop-color="#1B5DA8"/></linearGradient>'
    '</defs><g transform="scale(1.25) translate(-20 -20)"><rect x="20" y="20" width="160" height="160" '
    'rx="36" fill="url(#g)"/><rect x="30" y="30" width="140" height="140" rx="28" fill="none" '
    'stroke="#fff" stroke-opacity="0.16" stroke-width="1.2"/><path d="M132.70 70.56 A44 44 0 1 0 '
    '103.07 143.89" fill="none" stroke="#fff" stroke-width="9"/><path d="M108.40 143.19 A44 44 0 0 0 '
    '132.70 129.44" fill="none" stroke="#8FBBEA" stroke-width="9"/></g></svg>'
)

HEAD_META = """<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>COIR — imposto de renda da bolsa calculado no seu computador</title>
<meta name="description" content="Programa gratuito para Windows que importa notas de corretagem SINACOR e planilhas da B3, calcula o preço médio, apura o IR mensal de renda variável e prepara a DARF e a declaração anual. CPF, conta, quantidades e valores não saem do computador.">
<meta name="google-site-verification" content="vDjlNKkJJRVfJJTE-ybAxmtGzT-z72kWETuAConlxOg">
<link rel="canonical" href="https://coir.com.br/">{ROBOTS}
<meta http-equiv="Content-Security-Policy" content="{CSP}">
<meta name="referrer" content="strict-origin-when-cross-origin">
<link rel="icon" href="{R}favicon.svg" type="image/svg+xml">
<meta name="theme-color" content="{TEMA}">
<meta property="og:title" content="COIR — IR da bolsa no seu computador">
<meta property="og:description" content="Notas de corretagem → preço médio → IR mensal → DARF → declaração anual. Gratuito, no seu computador.">
<meta property="og:url" content="https://coir.com.br/">
<meta property="og:type" content="website">
<meta property="og:locale" content="pt_BR">
<meta property="og:image" content="https://coir.com.br/docs/social-preview-v3.png">
<meta property="og:image:width" content="1280">
<meta property="og:image:height" content="640">
<meta property="og:image:alt" content="COIR versão 3: o Painel do programa com a DARF da vez e o resultado mês a mês">
<meta name="twitter:card" content="summary_large_image">
<script type="application/ld+json">
{"@context":"https://schema.org","@type":"SoftwareApplication","name":"COIR","applicationCategory":"FinanceApplication",
 "operatingSystem":"Windows 10, Windows 11","offers":{"@type":"Offer","price":"0","priceCurrency":"BRL"},
 "url":"https://coir.com.br/","license":"https://www.gnu.org/licenses/agpl-3.0.html",
 "description":"Controle de operações e imposto de renda de renda variável para pessoa física na B3."}
</script>"""


def head(raiz: str, tema: str, exemplo: bool) -> str:
    robots = '\n<meta name="robots" content="noindex">' if exemplo else ""
    return HEAD_META.replace("{ROBOTS}", robots).replace("{R}", raiz).replace("{TEMA}", tema)


# ------------------------------------------------------------------ página
def inicial(raiz: str, exemplo: bool, servico: Servico = SERVICO) -> str:
    v2 = V2.read_text(encoding="utf-8")
    css = v2[v2.index("<style>") : v2.index("</style>") + len("</style>")]
    css = css.replace(
        "</style>",
        (
            ".topo{padding:10px 0 26px}\n"
            ".topo .wrap{gap:0}\n"
            ".barra{padding-bottom:14px;margin-bottom:26px;border-bottom:1px solid #ffffff1f}\n"
            ".barra{display:flex;align-items:center;justify-content:space-between;gap:16px;"
            "flex-wrap:wrap}\n"
            ".marca{display:flex;align-items:center;gap:10px;color:#fff;text-decoration:none;"
            "font-weight:800;font-size:22px;letter-spacing:.02em}\n"
            ".simbolo{width:34px;height:34px;flex:none}\n"
            ".apresentacao{margin-top:0;max-width:52em}\n"
            ".apresentacao h1 .sigla{position:absolute;width:1px;height:1px;overflow:hidden;"
            "clip:rect(0 0 0 0)}\n"  # a marca da barra já diz COIR; o h1 continua com o nome
            ".apresentacao h1 .nome{margin:0;font-size:clamp(24px,3.2vw,34px);color:#fff;"
            "line-height:1.15;font-weight:800}\n"
            ".apresentacao .resumo{font-size:17px;margin-top:10px}\n"
            ".acoes{margin-top:16px}\n"
            ".privacidade{margin-top:34px;padding:16px 20px;background:#e8f5ec;border-left:5px solid "
            "var(--verde);border-radius:0 6px 6px 0;max-width:46em}\n"
            ".pequeno{font-size:15px;color:var(--suave)}\n"
            ".botao.claro{color:var(--marinho);border-color:var(--linha)}\n"
            ".avisos{display:grid;gap:8px;max-width:560px;margin-top:12px}\n"
            ".avisos .linha-form{display:flex;gap:8px;flex-wrap:wrap}\n"
            ".avisos input[type=email]{flex:1 1 240px;padding:10px 12px;border-radius:8px;border:1px solid var(--linha,#999);font:inherit;background:transparent;color:inherit}\n"
            ".avisos textarea,.avisos input[type=text]{padding:10px 12px;border-radius:8px;border:1px solid var(--linha,#999);font:inherit;background:transparent;color:inherit}\n"
            ".avisos :disabled{opacity:.6;cursor:not-allowed}\n"
            ".botao.claro:hover{border-color:var(--marinho)}\n"
            # menu do topo: quebra a linha em tela estreita em vez de alargar a página
            ".topo nav{flex-wrap:wrap;row-gap:4px}\n"
            ".topo nav a{white-space:nowrap}\n"
            "@media (max-width:560px){.topo nav{justify-content:flex-start;column-gap:16px}}\n"
            # topo com o vídeo ao lado do texto (embaixo no celular)
            ".apresentacao.heroi{max-width:none;display:grid;grid-template-columns:minmax(0,1.05fr) "
            "minmax(0,1fr);gap:40px;align-items:center}\n"
            "@media (max-width:860px){.apresentacao.heroi{grid-template-columns:minmax(0,1fr);gap:26px}}\n"
            ".video{position:relative;aspect-ratio:16/9;border-radius:8px;overflow:hidden;"
            "background:#0b1f33;box-shadow:0 8px 30px #0006}\n"
            ".video a,.video iframe{display:block;width:100%;height:100%;border:0}\n"
            ".video img{width:100%;height:100%;object-fit:cover}\n"
            ".video .tocar{position:absolute;left:14px;bottom:14px;display:flex;align-items:center;"
            "gap:10px;background:var(--verde);color:#fff;font-weight:700;font-size:16px;"
            "padding:9px 16px 9px 12px;border-radius:999px;box-shadow:0 4px 18px #0007;"
            "transition:background-color .15s}\n"
            ".video a:hover .tocar{background:var(--verde-escuro)}\n"
            ".video .tocar svg{width:20px;height:20px;fill:#fff}\n"
            ".video a:focus-visible{outline:3px solid var(--foco);outline-offset:-3px}\n"
            ".video-aviso{font-size:14px;color:#b6c8da;margin:8px 0 0}\n"
            ".video-aviso a{color:inherit}\n"
            # depoimentos (a seção só existe com depoimento autorizado)
            ".depoimentos{display:grid;gap:20px;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));"
            "margin:0 0 14px;padding:0;list-style:none}\n"
            ".depoimentos li{background:var(--papel);border:1px solid var(--linha);border-left:5px solid "
            "var(--verde);border-radius:0 8px 8px 0;padding:18px 20px}\n"
            ".depoimentos blockquote{margin:0;font-size:16.5px}\n"
            '.depoimentos blockquote::before{content:"\\201C";font:800 44px/0 Georgia,serif;'
            "color:var(--verde);vertical-align:-18px;margin-right:4px}\n"
            ".depoimentos .autor{margin:10px 0 0;font-size:14.5px;color:var(--suave);font-weight:600}\n"
            # formulário de mensagens
            ".avisos select{padding:10px 12px;border-radius:8px;border:1px solid var(--linha,#999);"
            "font:inherit;background:transparent;color:inherit}\n"
            ".avisos .autoriza{display:flex;align-items:flex-start;gap:8px;font-size:15.5px}\n"
            ".avisos .autoriza input{margin-top:6px;flex:none}\n"
            ".alerta-dados{margin:0 0 6px;font-size:15px;background:#fff5e0;border-left:4px solid "
            "var(--foco);padding:10px 14px;border-radius:0 6px 6px 0}\n"
            ".caminhos{margin:0 0 16px;padding-left:22px}\n"
            ".caminhos li{margin:0 0 8px}\n"
            "</style>"
        ),
    )
    lgpd = LGPD.replace("{ENVIO}", servico.envio)
    mensagem_lgpd = MENSAGEM_LGPD.replace("{RECEBE}", servico.recebe)
    caminhos = "\n".join(
        f"      <li><strong>{caso}</strong> {caminho}</li>" for caso, caminho in SUPORTE_CAMINHOS
    )
    passos = "\n".join(
        f"      <li>\n        <h3>{t}</h3>\n        <p>{p}</p>\n"
        + (f'        <p class="nota">{n}</p>\n' if n else "")
        + "      </li>"
        for t, p, n in PASSOS
    )
    mercados = "\n".join(
        f"      <li><strong>{t}</strong><span>{s}</span></li>" for t, s in MERCADOS
    )
    recursos = "\n".join(f"        <li>{r}</li>" for r in RECURSOS)
    historia = "\n".join(
        f"      <li><strong>{a}</strong><span>{t}</span></li>" for a, t in HISTORIA
    )
    telas = "\n".join(f"      <div><dt>{t}</dt><dd>{d}</dd></div>" for t, d in TELAS)
    figuras = "\n".join(
        f'      <figure><button type="button"><span class="moldura"><img src="{raiz}docs/site/imagens/{a}" '
        f'loading="lazy" alt="{alt}"></span><figcaption>{leg}</figcaption></button></figure>'
        for a, alt, leg in IMAGENS
    )
    duvidas = "\n".join(
        f"      <h3>{q}</h3>\n      <p>{r.replace('{R}', raiz)}</p>" for q, r in DUVIDAS
    )
    script = v2[v2.index("  // Carrossel de telas.") : v2.index("})();")]
    lista = depoimentos()
    menu_depoimentos = '\n        <a href="#depoimentos">Depoimentos</a>' if lista else ""
    assuntos = "".join(f"<option>{a}</option>" for a in ASSUNTOS)
    assistir = f"https://www.youtube.com/watch?v={VIDEO_ID}"
    video = (
        f'      <div>\n        <div class="video"><a id="video-capa" href="{assistir}" '
        f'data-video="{VIDEO_ID}" data-titulo="{VIDEO_TITULO}" '
        f'aria-label="Assistir ao vídeo {VIDEO_TITULO} ({VIDEO_DURACAO[1]})">'
        f'<img src="{raiz}docs/site/imagens/{VIDEO_CAPA}" width="960" height="540" alt="">'
        '<span class="tocar"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 4l14 8-14 8z"/></svg>'
        f"Assistir · {VIDEO_DURACAO[0]}</span></a></div>\n"
        '        <p class="video-aviso">O vídeo vem do YouTube e só é carregado quando você clica. '
        f'<a href="{assistir}">Ver no YouTube</a></p>\n      </div>'
    )
    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<!-- Exemplo 1 do site da v3: o visual do site inicial (marinho e verde), texto da v3. -->
{head(raiz, "#102a43", exemplo)}
{css}
</head>
<body>

<header class="topo">
  <div class="wrap">
    <div class="barra">
      <a class="marca" href="#" aria-label="COIR, início">{SIMBOLO}<span>COIR</span></a>
      <nav aria-label="Atalhos">
        <a href="#como-usar">Como usar</a>
        <a href="#controle">O que faz</a>
        <a href="#telas-lista">Telas</a>
        <a href="#duvidas">Dúvidas</a>{menu_depoimentos}
        <a href="#mensagem">Fale conosco</a>
        <a href="#contato">Avisos</a>
        <a href="#corretora">Suporte</a>
      </nav>
    </div>
    <div class="apresentacao heroi">
      <div class="texto">
        <h1><span class="sigla">COIR</span> <span class="nome">Controle de Operações e Imposto de Renda da bolsa</span></h1>
        <p class="resumo">{RESUMO}</p>
        <div class="acoes">
          <a class="botao principal" id="baixar" href="{GH}/releases/latest/download/COIR-windows.zip">Baixar para Windows</a>
          <a class="botao secundario" href="{raiz}docs/manual/">Ler o manual</a>
        </div>
        <p class="versao" id="versao">Gratuito, para Windows 10 ou 11. Não precisa instalar nada.</p>
      </div>
{video}
    </div>
  </div>
</header>

<main>

<section id="como-usar">
  <div class="wrap">
    <h2>Como usar</h2>
    <p class="intro">Não precisa de Excel, Python nem Java: o programa vem pronto. Em quatro passos, as notas viram apuração, DARF e declaração.</p>
    <ol class="passos">
{passos}
    </ol>
    <div class="privacidade">
      <strong>Seus dados ficam com você.</strong> O COIR roda só no seu computador. CPF, conta, quantidades e valores nunca são enviados. Para buscar eventos e proventos, o COIR pode consultar a B3 pelos códigos das empresas e dos fundos das suas notas, e só com a sua autorização.
    </div>
  </div>
</section>

<section id="controle">
  <div class="wrap">
    <h2>O que o COIR controla</h2>
    <p class="intro">Notas de corretagem da B3 (Brasil, Bolsa e Balcão) nos mercados:</p>
    <ul class="mercados">
{mercados}
    </ul>
    <div class="historia coluna-leitura">
      <ul class="recursos">
{recursos}
      </ul>
    </div>
    <h2 style="margin-top:56px">História</h2>
    <ol class="linha-tempo">
{historia}
    </ol>
    <p class="coluna-leitura" style="margin-top:28px">Desde o início, o objetivo foi a simplicidade e a correção dos dados extraídos e contabilizados.</p>
  </div>
</section>

<section id="telas-lista">
  <div class="wrap">
    <h2>As telas do COIR</h2>
    <p class="intro">O que cada tela do programa faz. O <a href="{raiz}docs/manual/">manual</a> tem o passo a passo de cada uma.</p>
    <dl class="planilhas">
{telas}
    </dl>
  </div>
</section>

<section id="telas">
  <div class="wrap">
    <h2>Telas do sistema</h2>
    <p class="intro">Use as setas ou deslize para ver as telas. Clique em uma imagem para ampliar.</p>
    <div class="carrossel" role="region" aria-roledescription="carrossel" aria-label="Telas do sistema">
    <button type="button" class="seta ant" aria-label="Telas anteriores" disabled><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M15 4 7 12l8 8"/></svg></button>
    <button type="button" class="seta prox" aria-label="Próximas telas"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m9 4 8 8-8 8"/></svg></button>
    <div class="galeria" id="galeria">
{figuras}
    </div>
    </div>
  </div>
</section>

<section id="duvidas">
  <div class="wrap">
    <h2>Dúvidas frequentes</h2>
    <div class="faq coluna-leitura">
{duvidas}
    </div>
  </div>
</section>
{secao_depoimentos(lista)}
<section id="mensagem">
  <div class="wrap">
    <h2>Fale com o COIR</h2>
    <p class="intro">{MENSAGEM_TEXTO}</p>
    <form id="form-mensagem" class="avisos" method="post">
      <p class="alerta-dados">{MENSAGEM_PRIVACIDADE}</p>
      <label for="mensagem-assunto">Assunto</label>
      <select id="mensagem-assunto" name="assunto" required>{assuntos}</select>
      <label for="mensagem-texto">Mensagem</label>
      <textarea id="mensagem-texto" name="mensagem" rows="5" required maxlength="3000"></textarea>
      <label for="mensagem-nome">Como quer ser chamado (opcional)</label>
      <input id="mensagem-nome" type="text" name="nome" maxlength="40" autocomplete="nickname" placeholder="Ex.: Ana ou A. S.">
      <label for="mensagem-email">Seu e-mail, se quiser resposta (opcional)</label>
      <div class="linha-form">
        <input id="mensagem-email" type="email" name="email" autocomplete="email" pattern="[^@ ]+@[^@ ]+[.][^@ ]+" title="E-mail completo, como voce@exemplo.com" maxlength="254" placeholder="voce@exemplo.com">
      </div>
      <label class="autoriza"><input type="checkbox" name="autoriza_publicar" value="sim"> <span>{AUTORIZA}</span></label>
      <div><button type="submit" class="botao principal">Enviar mensagem</button></div>
      <input type="hidden" name="_subject" value="COIR: mensagem do site">
      <input type="text" name="_gotcha" tabindex="-1" autocomplete="off" aria-hidden="true" style="position:absolute;left:-9999px;width:1px;height:1px;opacity:0">
      <p id="mensagem-situacao" class="pequeno" role="status"></p>
    </form>
    <p class="pequeno">{mensagem_lgpd}</p>
  </div>
</section>

<section id="contato">
  <div class="wrap">
    <h2>Avisos de versão nova</h2>
    <p class="intro">{CONTATO_TEXTO}</p>
    <form id="form-avisos" class="avisos" method="post">
      <label for="avisos-email">Seu e-mail</label>
      <div class="linha-form">
        <input id="avisos-email" type="email" name="email" required autocomplete="email" pattern="[^@ ]+@[^@ ]+[.][^@ ]+" title="E-mail completo, como voce@exemplo.com" maxlength="254" placeholder="voce@exemplo.com">
        <button type="submit" class="botao principal">Quero ser avisado</button>
      </div>
      <input type="hidden" name="_subject" value="COIR: aviso de versão nova">
      <input type="text" name="_gotcha" tabindex="-1" autocomplete="off" aria-hidden="true" style="position:absolute;left:-9999px;width:1px;height:1px;opacity:0">
      <p id="avisos-situacao" class="pequeno" role="status"></p>
    </form>
    <p class="pequeno">{lgpd}</p>
  </div>
</section>

<section id="corretora">
  <div class="wrap">
    <h2>Suporte e pedido de corretora</h2>
    <ul class="caminhos">
{caminhos}
    </ul>
    <p>{SUPORTE_TEXTO}</p>
    <p>{PEDIDO_TEXTO}</p>
    <form id="form-pedido" class="avisos" method="post">
      <label for="pedido-corretora">Corretora</label>
      <input id="pedido-corretora" type="text" name="corretora" required maxlength="80" placeholder="Ex.: Nova Corretora">
      <label for="pedido-segmento">Segmento e ano das notas</label>
      <input id="pedido-segmento" type="text" name="segmento" maxlength="120" placeholder="Ex.: Bovespa, 2024 e 2025">
      <label for="pedido-mensagem">O que o COIR mostrou na importação (apague os nomes de arquivos)</label>
      <textarea id="pedido-mensagem" name="mensagem" rows="4" maxlength="2000"></textarea>
      <label for="pedido-email">Seu e-mail, se quiser resposta (opcional)</label>
      <div class="linha-form">
        <input id="pedido-email" type="email" name="email" autocomplete="email" pattern="[^@ ]+@[^@ ]+[.][^@ ]+" title="E-mail completo, como voce@exemplo.com" maxlength="254" placeholder="voce@exemplo.com">
        <button type="submit" class="botao principal">Enviar pedido</button>
      </div>
      <input type="hidden" name="_subject" value="COIR: pedido de corretora">
      <input type="text" name="_gotcha" tabindex="-1" autocomplete="off" aria-hidden="true" style="position:absolute;left:-9999px;width:1px;height:1px;opacity:0">
      <p id="pedido-situacao" class="pequeno" role="status"></p>
    </form>
    <p class="pequeno">{mensagem_lgpd}</p>
  </div>
</section>

</main>

<footer>
  <div class="wrap">
    <span>COIR é gratuito e software livre (licença AGPL-3.0). <a href="{GH}">Código-fonte</a> · <a href="{raiz}legacy/">Versão 2 (planilha)</a> · <a href="{raiz}docs/manual/se-nao-abrir.html">Se não abrir</a></span>
    <span>Suporte: <a href="mailto:{EMAIL_SUPORTE}">{EMAIL_SUPORTE}</a> · <a href="{INSTAGRAM}">Instagram</a> e <a href="{YOUTUBE}">YouTube</a>: {PERFIL} · Não substitui a orientação de um contador.</span>
    <span>Guias: <a href="{raiz}guias/extrair-notas-de-corretagem-sinacor-para-excel/">Notas de corretagem SINACOR para Excel</a> · <a href="{raiz}guias/planilhas-darf-irrf-irpf/">DARF, IRRF e declaração do IRPF</a> · <a href="{raiz}guias/corretoras-e-mercados-compativeis/">Corretoras e mercados compatíveis</a></span>
  </div>
</footer>

<dialog id="ampliada" aria-label="Imagem ampliada">
  <form method="dialog"><button type="submit">Fechar</button></form>
  <div class="moldura"><img id="ampliada-img" src="" alt=""></div>
  <p id="ampliada-legenda"></p>
</dialog>

<script>
(function () {{
{script_forms(servico)}
{script}}})();
</script>
</body>
</html>
"""


CSP = (
    "default-src 'self'; script-src {HASHES}; style-src 'self' 'unsafe-inline'; img-src 'self' data:; "
    "connect-src https://api.github.com {FORMULARIO}; frame-src https://www.youtube-nocookie.com; "
    "form-action 'self' {FORMULARIO}; "
    "object-src 'none'; base-uri 'none'"
)


class _Scripts(HTMLParser):
    """Conteúdo de cada <script> executável da página (o JSON-LD é dado e não roda)."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=False)
        self.scripts: list[str] = []
        self._partes: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tipo = (dict(attrs).get("type") or "").lower()
        if tag == "script" and tipo in ("", "text/javascript", "module"):
            self._partes = []

    def handle_data(self, data: str) -> None:
        if self._partes is not None:
            self._partes.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "script" and self._partes is not None:
            self.scripts.append("".join(self._partes))
            self._partes = None


def scripts_da_pagina(pagina: str) -> list[str]:
    leitor = _Scripts()
    leitor.feed(pagina)
    leitor.close()
    return leitor.scripts


def com_csp(pagina: str, servico: Servico = SERVICO) -> str:
    """Preenche a CSP com o hash de cada script da página (o JSON-LD é dado, não roda)."""
    scripts = scripts_da_pagina(pagina)
    hashes = " ".join(
        "'sha256-" + base64.b64encode(hashlib.sha256(s.encode("utf-8")).digest()).decode() + "'"
        for s in scripts
    )
    csp = CSP.replace("{HASHES}", hashes or "'none'").replace("{FORMULARIO}", servico.origens)
    return pagina.replace("{CSP}", csp, 1)


def gravar(caminho: Path, texto: str) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    caminho.write_text(texto, encoding="utf-8", newline="\n")
    print(caminho.relative_to(REPO).as_posix(), len(texto.splitlines()), "linhas")


def pagina_inicial(servico: Servico = SERVICO) -> str:
    """O site/index.html publicado (na raiz do site)."""
    return com_csp(inicial("./", exemplo=False, servico=servico), servico)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        raise SystemExit(__doc__)
    gravar(REPO / "site" / "index.html", pagina_inicial())
