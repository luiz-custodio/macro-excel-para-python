# -*- coding: utf-8 -*-
"""
Tira dos arquivos gravados pelo Excel o que identifica a maquina onde foram
gerados: autor, ultimo usuario que salvou e o caminho da pasta. Nenhuma celula,
formato ou grafico e alterado; as outras partes do arquivo sao copiadas como
estao.

    python _gerador/limpar_metadados.py
"""

import re
import zipfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent

_CAMINHO = re.compile(rb"<mc:AlternateContent[^>]*>\s*<mc:Choice Requires=\"x15\">\s*"
                      rb"<x15ac:absPath.*?</mc:AlternateContent>", re.S)
_AUTOR = re.compile(rb"<(dc:creator|cp:lastModifiedBy)>.*?</\1>", re.S)


def limpar(caminho):
    with zipfile.ZipFile(caminho) as origem:
        partes = [(info, origem.read(info.filename)) for info in origem.infolist()]
    mudou = False
    for posicao, (info, dados) in enumerate(partes):
        if info.filename == "xl/workbook.xml":
            novo = _CAMINHO.sub(b"", dados)
        elif info.filename == "docProps/core.xml":
            novo = _AUTOR.sub(lambda m: b"<" + m.group(1) + b"></" + m.group(1) + b">", dados)
        else:
            continue
        if novo != dados:
            partes[posicao] = (info, novo)
            mudou = True
    if mudou:
        with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as destino:
            for info, dados in partes:
                destino.writestr(info, dados)
    return mudou


def main():
    arquivos = [RAIZ / "comissoes.xlsm", RAIZ / "modelo.xlsx"]
    arquivos += sorted((RAIZ / "referencia_excel").glob("*.xlsx"))
    limpos = sum(limpar(arquivo) for arquivo in arquivos)
    print(f"{limpos} de {len(arquivos)} arquivos limpos")


if __name__ == "__main__":
    main()
