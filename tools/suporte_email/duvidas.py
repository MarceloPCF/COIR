"""Memória das dúvidas dos usuários (``duvidas.json``, fora do repositório).

Cada tema (``slug`` dado pelo agente, ex.: ``darf-emitir``) guarda a pergunta em forma geral, a
última resposta dada, telas e fontes do manual e quantas vezes apareceu. O agente consulta antes
de responder (respostas coerentes) e os temas recorrentes viram sugestões para as "Dúvidas
frequentes" do site. Todo texto passa pela máscara; nada identifica quem perguntou.
"""

from __future__ import annotations

import re
from pathlib import Path

from pydantic import BaseModel, Field

from tools.suporte_email.mascara import mascarar

TEMA = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+){0,6}$")
EXEMPLOS = 3


class Duvida(BaseModel):
    tema: str
    pergunta: str
    resposta: str
    telas: list[str] = Field(default_factory=list)
    fontes: list[str] = Field(default_factory=list)
    vezes: int = 0
    primeira: str
    ultima: str
    exemplos: list[str] = Field(default_factory=list)  # outras formas da pergunta


class Memoria(BaseModel):
    duvidas: dict[str, Duvida] = Field(default_factory=dict)

    @classmethod
    def carregar(cls, pasta: Path) -> Memoria:
        arquivo = pasta / "duvidas.json"
        if not arquivo.exists():
            return cls()
        return cls.model_validate_json(arquivo.read_text(encoding="utf-8"))

    def salvar(self, pasta: Path) -> None:
        arquivo = pasta / "duvidas.json"
        temporario = arquivo.with_suffix(".tmp")
        temporario.write_text(self.model_dump_json(indent=1), encoding="utf-8")
        temporario.replace(arquivo)

    def registrar(
        self,
        *,
        tema: str,
        pergunta: str,
        resposta: str,
        tela: str | None,
        fonte: str | None,
        quando: str,
    ) -> Duvida:
        pergunta, resposta = mascarar(pergunta).strip(), mascarar(resposta).strip()
        duvida = self.duvidas.get(tema)
        if duvida is None:
            duvida = Duvida(
                tema=tema, pergunta=pergunta, resposta=resposta, primeira=quando, ultima=quando
            )
            self.duvidas[tema] = duvida
        else:
            if pergunta != duvida.pergunta and pergunta not in duvida.exemplos:
                duvida.exemplos = [*duvida.exemplos, pergunta][-EXEMPLOS:]
            duvida.resposta = resposta
            duvida.ultima = max(duvida.ultima, quando)
        duvida.vezes += 1
        for lista, valor in ((duvida.telas, tela), (duvida.fontes, fonte)):
            if valor and valor not in lista:
                lista.append(mascarar(valor)[:120])
        return duvida

    def ordenadas(self) -> list[Duvida]:
        return sorted(self.duvidas.values(), key=lambda d: (-d.vezes, d.tema))


def perguntas_do_site(index_html: str) -> list[str]:
    """Perguntas já publicadas na seção "Dúvidas frequentes" do site (``<h3>`` de ``.faq``)."""
    inicio = index_html.find('id="duvidas"')
    if inicio < 0:
        return []
    fim = index_html.find("</section>", inicio)
    trecho = index_html[inicio : fim if fim > 0 else None]
    return [re.sub(r"<[^>]+>", "", h).strip() for h in re.findall(r"<h3>(.*?)</h3>", trecho)]


def sugestoes_para_o_site(memoria: Memoria, publicadas: list[str], minimo: int = 2) -> str:
    """Markdown com os temas recorrentes, marcando os que o site já cobre (por palavras)."""

    def _palavras(texto: str) -> set[str]:
        return {p for p in re.findall(r"\w{4,}", texto.lower())}

    linhas = [
        "# Dúvidas frequentes: sugestões para o site",
        "",
        f"Temas com {minimo} ou mais ocorrências. Revise o texto antes de publicar.",
        "",
    ]
    for d in memoria.ordenadas():
        if d.vezes < minimo:
            continue
        perto = [p for p in publicadas if len(_palavras(p) & _palavras(d.pergunta)) >= 2]
        situacao = f'o site já tem algo parecido: "{perto[0]}"' if perto else "não está no site"
        linhas += [
            f"## {d.pergunta}",
            "",
            f"- Tema `{d.tema}`, {d.vezes} vezes (de {d.primeira[:10]} a {d.ultima[:10]}); "
            f"{situacao}.",
            f"- Resposta usada: {d.resposta}",
        ]
        if d.telas:
            linhas.append(f"- Telas: {', '.join(d.telas)}")
        linhas.append("")
    return "\n".join(linhas)
