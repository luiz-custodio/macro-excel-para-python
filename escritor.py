# -*- coding: utf-8 -*-
"""
Grava um .xlsx trocando so os valores das celulas e preservando o resto do
modelo byte a byte.

Por que nao gravar com openpyxl
-------------------------------
O openpyxl nao reescreve um .xlsx: ele reconstroi o arquivo a partir do que
consegue representar, e o que nao cabe nesse modelo se perde. Medido neste
projeto, abrindo e salvando um extrato pelo openpyxl:

- o grafico e reconstruido e muda de aparencia (linhas de grade e borda);
- gravar os 40 arquivos leva 1,5 s, contra 0,1 s da troca direta.

A documentacao do openpyxl avisa ainda que formas presentes no arquivo se
perdem ao salvar, o que pesa em modelos mais elaborados que este.

Como funciona aqui
------------------
O modelo e um zip. Todas as partes sao copiadas sem tocar, menos duas:

- a planilha, onde so o conteudo das celulas e substituido. O estilo de cada
  celula (atributo s=) e mantido, entao formato de numero, cores, bordas,
  celulas mescladas e formatacao condicional continuam como no modelo;
- o grafico, onde os valores guardados em cache sao trocados pelos do arquivo
  que esta sendo gravado. O Excel recalcula o grafico ao abrir, mas outros
  visualizadores mostram o cache.

O modelo ja contem todas as celulas que o gerador escreve, entao nunca e
preciso inserir celula ou linha: e troca pura, e gravar cada arquivo vira uma
concatenacao de textos.
"""

import re
import zipfile

_RE_LINHA = re.compile(r'<row r="(\d+)"[^>]*>.*?</row>', re.S)
_RE_CELULA = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>.*?</c>)', re.S)
_RE_ESTILO = re.compile(r'\ss="(\d+)"')
_RE_PLANILHA = re.compile(r'Type="[^"]*/worksheet" Target="([^"]+)"|Target="([^"]+)" Type="[^"]*/worksheet"')
_RE_CACHE = re.compile(
    r'(<c:f>[^<]*?\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)</c:f><c:numCache>'
    r'(?:<c:formatCode>[^<]*</c:formatCode>)?<c:ptCount val="\d+"/>)(.*?)(</c:numCache>)', re.S)

_ESCAPE = {"&": "&amp;", "<": "&lt;", ">": "&gt;"}
ERROS = ("#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!")


def coluna(letras):
    """'A' -> 1, 'AB' -> 28."""
    numero = 0
    for letra in letras:
        numero = numero * 26 + ord(letra) - 64
    return numero


def _texto(texto):
    return "".join(_ESCAPE.get(letra, letra) for letra in texto)


def _numero(valor):
    numero = float(valor)
    if numero.is_integer() and abs(numero) < 1e15:
        return str(int(numero))
    return repr(numero)


def _celula(referencia, estilo, valor):
    """Serializa uma celula mantendo o estilo que ela tinha no modelo."""
    s = f' s="{estilo}"' if estilo else ""
    if valor is None or valor == "":
        return f'<c r="{referencia}"{s}/>'
    if isinstance(valor, str):
        if valor in ERROS:
            return f'<c r="{referencia}"{s} t="e"><v>{valor}</v></c>'
        return (f'<c r="{referencia}"{s} t="inlineStr"><is>'
                f'<t xml:space="preserve">{_texto(valor)}</t></is></c>')
    if isinstance(valor, bool):
        return f'<c r="{referencia}"{s} t="b"><v>{int(valor)}</v></c>'
    return f'<c r="{referencia}"{s}><v>{_numero(valor)}</v></c>'


class Modelo:
    """Modelo carregado uma vez e usado para gravar quantos arquivos for preciso.

    alvo = conjunto de (linha, coluna) que o gerador escreve.
    """

    def __init__(self, caminho, alvo):
        with zipfile.ZipFile(caminho) as arquivo:
            self.partes = [(info, arquivo.read(info.filename)) for info in arquivo.infolist()]
        conteudo = {info.filename: dados for info, dados in self.partes}

        relacoes = conteudo["xl/_rels/workbook.xml.rels"].decode("utf-8")
        achado = _RE_PLANILHA.search(relacoes)
        self.planilha = "xl/" + (achado.group(1) or achado.group(2)).lstrip("/")
        self.graficos = [nome for nome in conteudo if re.fullmatch(r"xl/charts/chart\d+\.xml", nome)]

        faltando = self._preparar(conteudo[self.planilha].decode("utf-8"), set(alvo))
        if faltando:
            exemplos = ", ".join(f"L{linha}C{col}" for linha, col in sorted(faltando)[:5])
            raise ValueError(f"O modelo não tem {len(faltando)} das células que o gerador "
                             f"escreve ({exemplos}...). Exporte o modelo de novo.")
        self._graficos = {nome: conteudo[nome].decode("utf-8") for nome in self.graficos}

    def _preparar(self, planilha, alvo):
        """Quebra a planilha em trechos fixos e buracos, um por celula a escrever."""
        self.pedacos = []          # texto fixo ou (referencia, estilo, linha, coluna)
        encontradas = set()
        posicao = 0
        linhas_alvo = {linha for linha, _ in alvo}
        for achado_linha in _RE_LINHA.finditer(planilha):
            linha = int(achado_linha.group(1))
            if linha not in linhas_alvo:
                continue
            for achado in _RE_CELULA.finditer(achado_linha.group(0)):
                col = coluna(achado.group(1))
                if (linha, col) not in alvo:
                    continue
                inicio = achado_linha.start() + achado.start()
                fim = achado_linha.start() + achado.end()
                self.pedacos.append(planilha[posicao:inicio])
                estilo = _RE_ESTILO.search(achado.group(3))
                self.pedacos.append((f"{achado.group(1)}{linha}",
                                     estilo.group(1) if estilo else None, linha, col))
                encontradas.add((linha, col))
                posicao = fim
        self.pedacos.append(planilha[posicao:])
        return alvo - encontradas

    @staticmethod
    def _cache_do_grafico(texto, valores):
        """Troca os valores em cache de cada serie pelos do arquivo atual."""
        def trocar(achado):
            col_inicio, lin_inicio = coluna(achado.group(2)), int(achado.group(3))
            col_fim, lin_fim = coluna(achado.group(4)), int(achado.group(5))
            pontos, indice = [], 0
            for linha in range(lin_inicio, lin_fim + 1):
                for col in range(col_inicio, col_fim + 1):
                    valor = valores.get((linha, col))
                    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
                        pontos.append(f'<c:pt idx="{indice}"><c:v>{_numero(valor)}</c:v></c:pt>')
                    indice += 1
            return achado.group(1) + "".join(pontos) + achado.group(7)
        return _RE_CACHE.sub(trocar, texto)

    def gravar(self, destino, valores):
        """valores = {(linha, coluna): valor} para todas as celulas do alvo."""
        trechos = []
        for pedaco in self.pedacos:
            if isinstance(pedaco, str):
                trechos.append(pedaco)
            else:
                referencia, estilo, linha, col = pedaco
                trechos.append(_celula(referencia, estilo, valores.get((linha, col))))
        novas = {self.planilha: "".join(trechos).encode("utf-8")}
        for nome, texto in self._graficos.items():
            novas[nome] = self._cache_do_grafico(texto, valores).encode("utf-8")

        with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as arquivo:
            for info, dados in self.partes:
                arquivo.writestr(info, novas.get(info.filename, dados))
