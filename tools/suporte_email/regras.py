"""Categorias, rótulos do Gmail e dicas determinísticas de classificação.

A lista de categorias é fechada: o plano do agente só pode usar estas chaves, e cada uma vira
um rótulo fixo no Gmail. As dicas (remetente conhecido, assunto gerado pela tela Suporte do
COIR, propaganda com "descadastrar") ajudam o agente, mas quem decide é ele, dentro das travas
do ``plano.py``.
"""

from __future__ import annotations

import re
from collections.abc import Collection

#: chave -> rótulo do Gmail ("/" cria a hierarquia de pastas).
CATEGORIAS: dict[str, str] = {
    "erro": "Suporte/Erro no programa",
    "nota": "Suporte/Nota não lida",
    "uso": "Suporte/Dúvida de uso",
    "fiscal": "Suporte/Dúvida fiscal",
    "sugestao": "Suporte/Sugestão",
    "agradecimento": "Suporte/Agradecimento",
    "parceria": "Contatos/Parceria e imprensa",
    "doacao": "Contatos/Doação",
    "youtube": "Plataformas/YouTube",
    "instagram": "Plataformas/Instagram",
    "github": "Plataformas/GitHub",
    "site": "Plataformas/Domínio e site",
    "conta": "Plataformas/Conta Google",
    "inscricao": "Contatos/Aviso de versões",
    "outros": "Outros",
}

#: Categorias de mensagens de pessoas (pedem resposta e contam no prazo de atraso).
CATEGORIAS_DE_USUARIO = frozenset(
    {"erro", "nota", "uso", "fiscal", "sugestao", "agradecimento", "parceria", "doacao"}
)

ROTULO_RASCUNHO = "Agente/Rascunho pronto"
ROTULO_PARA_VOCE = "Agente/Para você"
ROTULO_RESPONDIDO = "Agente/Respondido"
ROTULOS_ESTADO = (ROTULO_RASCUNHO, ROTULO_PARA_VOCE, ROTULO_RESPONDIDO)

#: Rascunhos semanais do Instagram, para o mantenedor copiar no celular.
ROTULO_REDES = "Redes sociais"

#: Domínios de serviços do próprio projeto: nunca lixeira nem spam (avisos de segurança,
#: cobrança, verificação de conta, notificações das plataformas).
DOMINIOS_PROTEGIDOS = (
    "google.com",
    "youtube.com",
    "instagram.com",
    "facebookmail.com",
    "meta.com",
    "github.com",
    "registro.br",
    "anthropic.com",
    "formspree.io",  # formulários do site (inscrição no aviso, pedido de corretora)
)

_DOMINIO_CATEGORIA = (
    ("youtube.com", "youtube"),
    ("instagram.com", "instagram"),
    ("facebookmail.com", "instagram"),
    ("github.com", "github"),
    ("registro.br", "site"),
    ("accounts.google.com", "conta"),
    ("google.com", "conta"),
)

_ASSUNTO_NOTAS = re.compile(
    r"^COIR\s+\S+\s+-\s+(?:notas para suporte|nota que o COIR não lê)", re.IGNORECASE
)
_ASSUNTO_REGISTRO = re.compile(r"^COIR\s+\S+\s+-\s+registro para suporte", re.IGNORECASE)


def dominio(endereco: str) -> str:
    return endereco.rsplit("@", 1)[-1].lower() if "@" in endereco else ""


def _casa_dominio(dom: str, base: str) -> bool:
    return dom == base or dom.endswith("." + base)


def protegido(endereco: str, extras: tuple[str, ...] = ()) -> bool:
    """Remetente que nunca pode ir para a lixeira nem para o spam."""
    endereco = endereco.lower()
    dom = dominio(endereco)
    for item in extras:
        item = item.removeprefix("@")  # "@dominio.com" vale como domínio
        if "@" in item:
            if endereco == item:
                return True
        elif _casa_dominio(dom, item):
            return True
    return any(_casa_dominio(dom, base) for base in DOMINIOS_PROTEGIDOS)


_ASSUNTO_INSCRICAO = re.compile(r"aviso de vers", re.IGNORECASE)
#: Assunto que o script do Google dá a cada envio (tools/site/formulario/Codigo.gs).
_ASSUNTO_FORMULARIO = re.compile(
    r"COIR: (?:mensagem do site|aviso de versão nova|pedido de corretora) \[[A-HJ-NP-R]{8}\]"
)


def eh_formulario_site(
    endereco: str, assunto: str, rotulos: Collection[str], *, conta: str
) -> bool:
    """Envio do site pelo script do Google: sai da conta do suporte para ela mesma.

    Só nesse caso o Reply-To é seguido, então a prova não pode ser o From, que qualquer um forja:
    é o rótulo ``\\Sent``, que o Gmail só põe no que a própria conta enviou.
    """
    return (
        endereco.lower() == conta.lower()
        and "\\Sent" in rotulos
        and _ASSUNTO_FORMULARIO.fullmatch(" ".join(assunto.split())) is not None
    )


def eh_inscricao_site(endereco: str, assunto: str, *, formulario: bool = False) -> bool:
    """E-mail do formulário "Avisos de versão nova" do site (o inscrito vem no corpo)."""
    return (formulario or _casa_dominio(dominio(endereco), "formspree.io")) and bool(
        _ASSUNTO_INSCRICAO.search(assunto)
    )


def extrair_inscrito(texto: str, ignorar: frozenset[str]) -> str | None:
    """O único endereço do corpo que não é do formulário nem da conta; ``None`` se ambíguo."""
    achados = {
        e.lower().rstrip(".")
        for e in re.findall(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", texto)
        if not _casa_dominio(dominio(e.lower()), "formspree.io") and e.lower() not in ignorar
    }
    return achados.pop() if len(achados) == 1 else None


def dicas(
    endereco: str,
    assunto: str,
    *,
    descadastrar: bool,
    envio_em_massa: bool,
    categoria_gmail: str | None,
) -> list[str]:
    """Pistas objetivas para o agente (não decidem nada sozinhas)."""
    saida: list[str] = []
    dom = dominio(endereco)
    for base, categoria in _DOMINIO_CATEGORIA:
        if _casa_dominio(dom, base):
            saida.append(f"remetente de plataforma: categoria provável '{categoria}'")
            break
    if _ASSUNTO_NOTAS.match(assunto):
        saida.append("assunto gerado pelo COIR (notas ou esqueleto): categoria provável 'nota'")
    if _ASSUNTO_REGISTRO.match(assunto):
        saida.append(
            "assunto gerado pela tela Suporte > Enviar o registro: categoria provável 'erro'"
        )
    if descadastrar:
        saida.append("tem cabeçalho List-Unsubscribe (lista de envio/propaganda)")
    if envio_em_massa:
        saida.append("marcado como envio em massa (Precedence: bulk/list)")
    if categoria_gmail:
        saida.append(f"o Gmail o pôs na aba '{categoria_gmail}'")
    return saida
