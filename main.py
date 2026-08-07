#!/usr/bin/env python3

import csv
import re
import sys
from itertools import batched
from pathlib import Path
from typing import Self

import openpyxl

CHUNK_SIZE = 5000

COLUNA_GRUPO = 0
COLUNA_COD_CLIENTE = 1
COLUNA_NOME_FALLBACK = 2
COLUNA_NOME = 3
COLUNA_VENDEDOR = 4
COLUNA_CIDADE = 5
COLUNA_TELEFONE_1 = 6
COLUNA_TELEFONE_2 = 7
COLUNA_CONTATO = 9
COLUNA_EMAIL = 10

CAMPOS_HEADER = [
    "Name",
    "Given Name",
    "Additional Name",
    "Family Name",
    "Yomi Name",
    "Given Name Yomi",
    "Additional Name Yomi",
    "Family Name Yomi",
    "Name Prefix",
    "Name Suffix",
    "Initials",
    "Nickname",
    "Short Name",
    "Maiden Name",
    "Birthday",
    "Gender",
    "Location",
    "Billing Information",
    "Directory Server",
    "Mileage",
    "Occupation",
    "Hobby",
    "Sensitivity",
    "Priority",
    "Subject",
    "Notes",
    "Language",
    "Photo",
    "Group Membership",
    "E-mail 1 - Type",
    "E-mail 1 - Value",
    "Phone 1 - Type",
    "Phone 1 - Value",
]


class Relatorios:
    """Arquivos de saída e contadores usados durante a validação.

    Usado como gerenciador de contexto: `with Relatorios() as rel:` abre os
    arquivos ao entrar e os fecha automaticamente ao sair.
    """

    def __init__(self) -> None:
        self.total_telefones_ruins = 0
        self.total_telefones_estranhos = 0

    def __enter__(self) -> Self:
        self.sujos = open("telefones_sujos.csv", "w", encoding="utf-8")
        self.estranhos = open("telefones_estranhos.csv", "w", encoding="utf-8")
        self.sem_telefone = open("sem_telefone.csv", "w", encoding="utf-8")
        self.todos_ruins = open(
            "contatos_com_telefone_todos_ruins.csv", "w", encoding="utf-8"
        )
        self.f14 = open("f14.txt", "w", encoding="utf-8")
        self.f13 = open("f13.txt", "w", encoding="utf-8")
        self.f12 = open("f12.txt", "w", encoding="utf-8")
        self.f11 = open("f11.txt", "w", encoding="utf-8")

        self.sujos.write("COD_CLIENTE,NOME,TELEFONE RUIM\n")
        self.estranhos.write("COD_CLIENTE,NOME,TELEFONE RUIM\n")
        self.sem_telefone.write("COD_CLIENTE,NOME\n")
        self.todos_ruins.write("NOME,WHATSAPP,TELEFONE 1,TELEFONE 2\n")
        return self

    def __exit__(self, _exc_type, _exc_value, _traceback) -> None:
        for arquivo in (
            self.sujos,
            self.estranhos,
            self.sem_telefone,
            self.todos_ruins,
            self.f14,
            self.f13,
            self.f12,
            self.f11,
        ):
            arquivo.close()

    def registrar_sujo(self, cod_cliente: str, nome: str, telefone: str) -> None:
        self.total_telefones_ruins += 1
        self.sujos.write(f"{cod_cliente},{nome},{telefone}\n")

    def registrar_estranho(self, cod_cliente: str, nome: str, telefone: str) -> None:
        self.total_telefones_estranhos += 1
        self.estranhos.write(f"{cod_cliente},{nome},{telefone}\n")

    def registrar_tamanho_invalido(
        self, tamanho: int, cod_cliente: str, telefone: str
    ) -> None:
        linha = f"{cod_cliente}, {telefone}\n"
        if tamanho == 14:
            self.f14.write(linha)
        elif tamanho == 13:
            self.f13.write(linha)
        elif tamanho == 12:
            self.f12.write(linha)
        else:
            self.f11.write(linha)


def get_cell(cell: object) -> str:
    """Converte uma célula do Excel em texto, tratando células vazias."""
    valor = str(cell).strip()
    return "" if valor == "None" else valor


def validar_telefone(rel: Relatorios, cod_cliente: str, nome: str, telefone: str):
    """Normaliza o telefone para somente dígitos e classifica como válido ou não.

    Retorna (telefone_somente_digitos, valido).
    """
    telefone_sujo = bool(re.findall("[^-(). 0-9]+", telefone))
    if telefone_sujo:
        rel.registrar_sujo(cod_cliente, nome, telefone)

    digitos = "".join(re.findall("[0-9]+", telefone))
    tamanho = len(digitos)
    valido = False

    if tamanho == 14:
        # 55 049 XXXXX-XXXX (não aceito)
        valido = digitos[0:3] == "550" and digitos[5] == "9"
    elif tamanho == 13:
        # 55 49 XXXXX-XXXX ou 55 049 XXXX-XXXX
        valido = digitos[0:2] == "55" and (digitos[2] == "0" or digitos[4] == "9")
    elif tamanho == 12:
        # 55 49 XXXX-XXXX ou 049 XXXXX-XXXX
        valido = digitos[0:2] == "55" or (digitos[0] == "0" and digitos[3] == "9")
    elif tamanho == 11:
        # 49 XXXXX-XXXX ou 049 XXXX-XXXX
        valido = digitos[0] == "0" or digitos[2] == "9"
    elif tamanho == 10:
        # 49 XXXX-XXXX: sempre válido
        valido = True
    elif tamanho == 9:
        # XXXXX-XXXX
        valido = digitos[0] == "9"
    elif tamanho == 8:
        # XXXX-XXXX: sempre válido
        valido = True

    # Proposital: inválido vai para o fXX.txt (por tamanho) e, se não tiver
    # caracteres estranhos, também para o estranhos.csv.
    if not valido and digitos:
        rel.registrar_tamanho_invalido(tamanho, cod_cliente, digitos)

    if not valido and not telefone_sujo and digitos:
        rel.registrar_estranho(cod_cliente, nome, digitos)

    return digitos, valido


def escrever_chunks(
    header: list[str],
    base_nome: str,
    linhas: list[list[str]],
    chunk_size: int = CHUNK_SIZE,
) -> None:
    for i, parte in enumerate(batched(linhas, chunk_size), start=1):
        with open(f"{base_nome}{i}.csv", "w", newline="", encoding="utf-8") as arquivo:
            writer = csv.writer(arquivo, lineterminator="\n")
            writer.writerow(header)
            writer.writerows(parte)


def main() -> None:
    xlfiles = sorted(Path(".").glob("*.xlsx"))
    if not xlfiles:
        sys.exit("Nenhum arquivo .xlsx encontrado no diretório atual.")
    arquivo = xlfiles[0]
    if len(xlfiles) > 1:
        print(f"AVISO: mais de um .xlsx encontrado, usando '{arquivo}'.")

    ws = openpyxl.load_workbook(arquivo).active

    linhas_todos: list[list[str]] = []
    linhas_limpos: list[list[str]] = []
    total_linhas = 0

    with Relatorios() as rel:
        for row in ws.values:
            total_linhas += 1
            if total_linhas == 1:
                continue  # cabeçalho

            grupo = get_cell(row[COLUNA_GRUPO])
            cod_cliente = get_cell(row[COLUNA_COD_CLIENTE])
            nome = get_cell(row[COLUNA_NOME]) or get_cell(row[COLUNA_NOME_FALLBACK])
            cod_vendedor = re.sub("[^0-9]", "", get_cell(row[COLUNA_VENDEDOR]))
            cidade = get_cell(row[COLUNA_CIDADE])
            contato = get_cell(row[COLUNA_CONTATO])
            if contato == "Sem contato cadastrado":
                contato = ""
            email = get_cell(row[COLUNA_EMAIL])

            telefones = [
                get_cell(tel) for tel in row[COLUNA_TELEFONE_1 : COLUNA_TELEFONE_2 + 1]
            ]
            telefones_validos: list[str] = []
            tem_telefone_bom = False

            for telefone in telefones:
                telefone, valido = validar_telefone(rel, cod_cliente, nome, telefone)
                if valido:
                    tem_telefone_bom = True
                    telefones_validos.append(telefone)

            tem_algum_telefone = any(telefones)
            if not tem_algum_telefone:
                rel.sem_telefone.write(f"{cod_cliente},{nome}\n")

            if not tem_telefone_bom:
                rel.todos_ruins.write(f"{cod_cliente},{','.join(telefones)},\n")

            nome_completo = f"{cod_cliente} - {nome}"
            if contato:
                nome_completo += f" - {contato}"
            nome_completo += f" - G{grupo} - V{cod_vendedor} - {cidade}"

            linha = [""] * len(CAMPOS_HEADER)
            linha[0] = linha[1] = nome_completo
            linha[CAMPOS_HEADER.index("E-mail 1 - Type")] = "* " if email else ""
            linha[CAMPOS_HEADER.index("E-mail 1 - Value")] = email
            linha[CAMPOS_HEADER.index("Phone 1 - Value")] = " ::: ".join(
                telefones_validos[:3]
            )

            linhas_todos.append(linha)
            if tem_telefone_bom and tem_algum_telefone:
                linhas_limpos.append(linha)

        linhas_todos.sort()

        escrever_chunks(CAMPOS_HEADER, "TODOS", linhas_todos, CHUNK_SIZE)
        escrever_chunks(CAMPOS_HEADER, "LIMPOS", linhas_limpos, CHUNK_SIZE)
    print(f"Total de linhas (inclui cabeçalho): {total_linhas}")
    print(f"Total de limpos: {len(linhas_limpos)}")
    print(f"Total geral: {len(linhas_todos)}")


if __name__ == "__main__":
    main()
