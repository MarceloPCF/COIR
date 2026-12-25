"""Uso:
  uv run python -m tools.referencias atualizar [--data AAAA-MM-DD] [--pasta data] [--resumo r.md]
  uv run python -m tools.referencias pacote --saida dist/   (zip de data/ + manifesto, no release)

  uv run python -m tools.referencias historico [--cache pasta] [--resumo r.md]
  uv run python -m tools.referencias pregao [--data AAAA-MM-DD] (0: com pregão; 10: sem pregão)
  uv run python -m tools.referencias cvm [--cache pasta] [--resumo r.md]
  uv run python -m tools.referencias selic [--data AAAA-MM-DD] [--resumo r.md]
  uv run python -m tools.referencias dolar [--data AAAA-MM-DD] [--resumo r.md]
  uv run python -m tools.referencias datar [--data AAAA-MM-DD]
  uv run python -m tools.referencias validade [--data AAAA-MM-DD]
  uv run python -m tools.referencias setores [--cadastro cad_cia_aberta.csv] [--resumo r.md]

``atualizar`` põe em dia as fontes públicas do pacote (Selic e dólar do BCB, eventos transcritos
dos avisos da CVM), regrava em data/ os arquivos que mudaram e escreve o resumo das mudanças
(corpo do PR). Sai com código 0 mesmo sem mudança. As tabelas da bolsa não vêm mais no pacote:
cada computador as coleta (ADR 0006). ``pregao`` diz se há pregão no dia.

``historico`` completa ``eventos_cvm.csv`` desde 2008 com o FRE da CVM, com a data com conferida
no COTAHIST da B3 (uns 1,5 GB de zips anuais; ``--cache`` guarda e reaproveita). O código de cada
companhia sai do FCA (``valores_mobiliarios_cvm.csv``). O histórico não muda de uma semana para
outra: roda à mão, e o resumo lista divergências e revisões.

``cvm`` refaz ``valores_mobiliarios_cvm.csv`` (códigos de negociação das companhias, pelo FCA) e
``fundos_cvm.csv`` (cotas de FII e Fiagro em bolsa, pelos informes mensais), dos dados abertos da
CVM. As linhas antigas continuam (a tabela nunca apaga).

``selic`` refaz só ``selic_mensal.csv`` (série 4390 do BCB, meses encerrados), sem consultar a B3.
Como o ``cvm``, não muda a data do pacote: serve para pôr a Selic em dia antes de cada versão do
programa (juros da DARF em atraso), mesmo com a coleta da B3 parada.

``dolar`` refaz só ``dolar_quinzena.csv`` (PTAX de compra do BCB do último dia útil da primeira
quinzena de cada mês, pelo mês de recebimento seguinte: a conversão do dividendo de BDR para o
carnê-leão). Como o ``selic``, não muda a data do pacote.

``datar`` põe em ``pacote.json`` a data do dia: é ela que faz o pacote ser publicado e baixado
pelos programas instalados. A coleta semanal roda depois dos comandos acima, se algo mudou.

``validade`` lista as tabelas que ninguém coleta sozinho e estão perto de vencer (calendário de
pregões, fichas do IRPF). Sai com código 0; sem nada a fazer, não escreve nada.

``setores`` refaz só ``setores_cvm.csv`` (setor de atividade de cada companhia, do cadastro de
companhias abertas da CVM, para a rosca da Carteira) e lista os setores que
``setores_grupos.csv`` ainda não agrupa. ``--cadastro`` lê um ``cad_cia_aberta.csv`` já baixado.
Como o ``selic``, não muda a data do pacote.
"""

import argparse
import csv
import logging
import sys
from datetime import date
from pathlib import Path

from coir.coleta import gerar, historico
from tools.referencias import cvm, fontes, pacote

DATA = Path(__file__).resolve().parents[2] / "data"
SEM_PREGAO = 10  # código de saída próprio: outro erro não pode passar por feriado


def a_vencer(pasta: Path, hoje: date) -> list[str]:
    """O que depende de alguém atualizar à mão e está acabando. A B3 publica em novembro ou
    dezembro o calendário do ano seguinte; o prazo da declaração começa em março."""
    itens: list[str] = []
    with (pasta / "feriados.csv").open(encoding="utf-8", newline="") as f:
        linhas = [(int(r["data"][:4]), "projeção" in r["descricao"]) for r in csv.DictReader(f)]
    oficial = max(ano for ano, projetado in linhas if not projetado)
    seguinte = hoje.year + (hoje.month == 12)
    if oficial < seguinte:
        itens.append(f"feriados.csv: {seguinte} ainda é projeção; confira o calendário da B3 e "
                     "gere de novo (tools/gerar_feriados.py)")  # fmt: skip
    if (ultimo := max(ano for ano, _ in linhas)) < hoje.year + 2:
        itens.append(f"feriados.csv: acaba em {ultimo}; sem o ano, o programa não calcula o "
                     "vencimento da DARF")  # fmt: skip
    if not (pasta / "irpf" / f"{seguinte}.yaml").is_file():
        itens.append(f"irpf/{seguinte}.yaml: faltam as fichas do exercício {seguinte}")
    return itens


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m tools.referencias")
    sub = parser.add_subparsers(dest="comando", required=True)
    atualizar = sub.add_parser("atualizar", help="Selic, dólar e eventos curados em data/")
    atualizar.add_argument("--data", type=date.fromisoformat, default=date.today())
    atualizar.add_argument("--pasta", type=Path, default=DATA)
    atualizar.add_argument("--resumo", type=Path, default=None)
    hist = sub.add_parser("historico", help="eventos desde 2008 (FRE da CVM + COTAHIST da B3)")
    hist.add_argument("--data", type=date.fromisoformat, default=date.today())
    hist.add_argument("--pasta", type=Path, default=DATA)
    hist.add_argument("--cache", type=Path, default=None, help="zips anuais baixados")
    hist.add_argument("--resumo", type=Path, default=None)
    dia = sub.add_parser("pregao", help="código 0 com pregão no dia, 10 sem pregão")
    dia.add_argument("--data", type=date.fromisoformat, default=date.today())
    dia.add_argument("--pasta", type=Path, default=DATA)
    cad = sub.add_parser("cvm", help="cadastros da CVM: códigos das companhias, FII e Fiagro")
    cad.add_argument("--data", type=date.fromisoformat, default=date.today())
    cad.add_argument("--pasta", type=Path, default=DATA)
    cad.add_argument("--cache", type=Path, default=None, help="zips anuais baixados")
    cad.add_argument("--resumo", type=Path, default=None)
    taxa = sub.add_parser("selic", help="só a Selic mensal do BCB (série 4390)")
    taxa.add_argument("--data", type=date.fromisoformat, default=date.today())
    taxa.add_argument("--pasta", type=Path, default=DATA)
    taxa.add_argument("--resumo", type=Path, default=None)
    cambio = sub.add_parser("dolar", help="só o dólar da quinzena (PTAX de compra do BCB)")
    cambio.add_argument("--data", type=date.fromisoformat, default=date.today())
    cambio.add_argument("--pasta", type=Path, default=DATA)
    cambio.add_argument("--resumo", type=Path, default=None)
    setor = sub.add_parser("setores", help="só o setor das companhias (cadastro da CVM)")
    setor.add_argument("--pasta", type=Path, default=DATA)
    setor.add_argument("--cadastro", type=Path, default=None, help="cad_cia_aberta.csv baixado")
    setor.add_argument("--resumo", type=Path, default=None)
    datar = sub.add_parser("datar", help="data do dia em pacote.json (publica pacote novo)")
    datar.add_argument("--data", type=date.fromisoformat, default=date.today())
    datar.add_argument("--pasta", type=Path, default=DATA)
    vence = sub.add_parser("validade", help="tabelas mantidas à mão perto de vencer")
    vence.add_argument("--data", type=date.fromisoformat, default=date.today())
    vence.add_argument("--pasta", type=Path, default=DATA)
    montar = sub.add_parser("pacote", help="zip de data/ com manifesto (SHA-256)")
    montar.add_argument("--pasta", type=Path, default=DATA)
    montar.add_argument("--saida", type=Path, required=True)
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    if args.comando == "atualizar":
        arquivos, resumo = gerar.atualizar_pacote(args.pasta, args.data, fontes.selic(),
                                                  fontes.dolar(args.data))  # fmt: skip
        mudaram = gerar.gravar(args.pasta, arquivos)
        texto = resumo.markdown(args.data)
        if args.resumo is not None:
            args.resumo.write_text(texto, encoding="utf-8")
        print(texto)
        print(f"arquivos alterados: {', '.join(mudaram) or 'nenhum'}")
        return 0
    if args.comando == "datar":
        if args.data < gerar.data_do_pacote(args.pasta):  # o programa só baixa pacote mais novo
            print("ERRO: data anterior à do pacote", file=sys.stderr)
            return 1
        # gerar.gravar não serve: para ele, só a data nova não é mudança
        (args.pasta / "pacote.json").write_text(
            gerar.pacote_json(args.pasta, args.data), encoding="utf-8", newline=""
        )
        print(f"pacote de {args.data:%d/%m/%Y}")
        return 0
    if args.comando == "validade":
        for item in a_vencer(args.pasta, args.data):
            print(f"- {item}")
        return 0
    if args.comando == "historico":
        companhias = {r["cnpj"]: r["ticker"][:4] for r in gerar.ler_csv(args.pasta / cvm.VALORES)}
        for r in gerar.ler_csv(gerar.EMISSORES_ANTIGOS):  # saíram da bolsa antes do FCA (2018)
            companhias.setdefault(r["cnpj"], r["emissor"])
        pares = historico.pares_de_troca(gerar.ler_csv(args.pasta / "trocas_ticker.csv"))
        eventos, revisao, series, calendario = fontes.historico_eventos(
            companhias, args.data, args.cache, pares=pares)  # fmt: skip
        arquivos, resumo = gerar.incorporar_eventos(args.pasta, eventos, args.data)
        juntos = gerar.eventos_dos_arquivos(arquivos)
        conferidos = gerar.sem_evento()
        resumo.revisao = [r.texto() for r in historico.cobertas(revisao, juntos, conferidos)]
        resumo.saltos = [s.texto() for s in historico.saltos(series, calendario, juntos,
                                                             conferidos, pares)]  # fmt: skip
        mudaram = gerar.gravar(args.pasta, arquivos)
        texto = resumo.markdown(args.data)
        if args.resumo is not None:
            args.resumo.write_text(texto, encoding="utf-8")
        print(texto)
        print(f"arquivos alterados: {', '.join(mudaram) or 'nenhum'}")
        return 0
    if args.comando == "cvm":
        valores, fundos_, ambiguos, faltas = fontes.cadastros_cvm(args.data, args.cache)
        valores = cvm.juntar(gerar.ler_csv(args.pasta / cvm.VALORES), valores, "ticker")
        fundos_ = cvm.juntar(gerar.ler_csv(args.pasta / cvm.FUNDOS), fundos_, "isin", ambiguos)
        mudaram = gerar.gravar(args.pasta, {
            cvm.VALORES: gerar.texto_csv(cvm.COLUNAS_VALORES, valores),
            cvm.FUNDOS: gerar.texto_csv(cvm.COLUNAS_FUNDOS, fundos_),
            # a data do pacote não muda (é a da última coleta completa); a lista de fontes, sim
            "pacote.json": gerar.pacote_json(args.pasta, gerar.data_do_pacote(args.pasta)),
        })  # fmt: skip
        n = cvm.contagens(valores, fundos_, ambiguos)
        texto = (
            f"{n['tickers']} códigos de {n['companhias']} companhias; {n['cotas']} cotas de "
            f"{n['fundos']} fundos ({n['ambiguos']} ISIN declarados por dois fundos, fora)"
            + "".join(f"\n- falta: {f}" for f in faltas)
        )
        if args.resumo is not None:
            args.resumo.write_text(texto, encoding="utf-8")
        print(texto)
        print(f"arquivos alterados: {', '.join(mudaram) or 'nenhum'}")
        return 0
    if args.comando == "selic":
        resumo = gerar.Resumo()
        linhas = gerar.juntar_selic(gerar.ler_csv(args.pasta / "selic_mensal.csv"),
                                    gerar.ler_selic(fontes.selic(), args.data), resumo)  # fmt: skip
        mudaram = gerar.gravar(args.pasta, {
            "selic_mensal.csv": gerar.texto_csv(("mes", "taxa"), linhas),
            # a data do pacote não muda (é a da última coleta completa)
            "pacote.json": (args.pasta / "pacote.json").read_text(encoding="utf-8"),
        })  # fmt: skip
        texto = (f"Selic até {linhas[-1]['mes'] if linhas else '-'}; "
                 f"{len(resumo.selic_nova)} meses novos ou revistos"
                 + "".join(f"\n- {m}" for m in resumo.selic_nova))  # fmt: skip
        if args.resumo is not None:
            args.resumo.write_text(texto, encoding="utf-8")
        print(texto)
        print(f"arquivos alterados: {', '.join(mudaram) or 'nenhum'}")
        return 0
    if args.comando == "dolar":
        resumo = gerar.Resumo()
        linhas = gerar.juntar_dolar(
            gerar.ler_csv(args.pasta / "dolar_quinzena.csv"),
            gerar.ler_dolar(fontes.dolar(args.data), args.data),
            resumo,
        )
        mudaram = gerar.gravar(args.pasta, {
            "dolar_quinzena.csv": gerar.texto_csv(gerar.COLUNAS_DOLAR, linhas),
            # a data do pacote não muda (é a da última coleta completa); a lista de fontes, sim
            "pacote.json": gerar.pacote_json(args.pasta, gerar.data_do_pacote(args.pasta)),
        })  # fmt: skip
        texto = (
            f"Dólar da quinzena até {linhas[-1]['mes'] if linhas else '-'}; "
            f"{len(resumo.dolar_novo)} meses novos ou revistos"
        )
        if args.resumo is not None:
            args.resumo.write_text(
                texto + "".join(f"\n- {m}" for m in resumo.dolar_novo), encoding="utf-8"
            )
        print(texto)
        print(f"arquivos alterados: {', '.join(mudaram) or 'nenhum'}")
        return 0
    if args.comando == "setores":
        if args.cadastro is None:
            novas = fontes.setores_cvm()  # sem setor, falha com GeracaoError
        else:
            novas = cvm.ler_setores(args.cadastro.read_bytes())
            if not novas:
                print(f"ERRO: {args.cadastro.name}: {cvm.FORMATO_MUDOU}", file=sys.stderr)
                return 1
        linhas = cvm.juntar_setores(gerar.ler_csv(args.pasta / cvm.SETORES), novas)
        mudaram = gerar.gravar(args.pasta, {
            cvm.SETORES: gerar.texto_csv(cvm.COLUNAS_SETORES, linhas),
            # a data do pacote não muda (é a da última coleta completa); a lista de fontes, sim
            "pacote.json": gerar.pacote_json(args.pasta, gerar.data_do_pacote(args.pasta)),
        })  # fmt: skip
        faltam = cvm.setores_sem_grupo(linhas, gerar.ler_csv(args.pasta / cvm.GRUPOS))
        texto = (f"{len(linhas)} companhias com setor; {len(faltam)} setores sem grupo em "
                 f"{cvm.GRUPOS}" + "".join(f"\n- {s}" for s in faltam))  # fmt: skip
        if args.resumo is not None:
            args.resumo.write_text(texto, encoding="utf-8")
        print(texto)
        print(f"arquivos alterados: {', '.join(mudaram) or 'nenhum'}")
        return 0
    if args.comando == "pregao":
        tem = gerar.houve_pregao(args.data, gerar.ler_csv(args.pasta / "feriados.csv"))
        print(f"{args.data}: {'com' if tem else 'sem'} pregão")
        return 0 if tem else SEM_PREGAO
    zip_ = pacote.montar(args.pasta, args.saida)
    print(zip_)
    return 0


if __name__ == "__main__":
    sys.exit(main())
