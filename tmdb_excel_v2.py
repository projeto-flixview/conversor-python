import os
import time
from pathlib import Path
import requests
import pandas as pd

TOKEN = os.getenv("TMDB_TOKEN")
BASE_URL = "https://api.themoviedb.org/3"
LIMITE_PAGINAS = 500
PASTA = Path(__file__).resolve().parent
ARQUIVO_ENTRADA = PASTA / "flixview_catalogo_completo.xlsx"
ARQUIVO_SAIDA = PASTA / "flixview_reviews.xlsx"
COLUNAS = ["author", "content", "rating"]

sessao = requests.Session()
sessao.headers.update({
    "Authorization": f"Bearer {TOKEN}",
    "accept": "application/json"
})


def consultar(endpoint, parametros=None):
    """Faz uma requisicao e retorna o JSON."""

    resposta = sessao.get(
        f"{BASE_URL}{endpoint}",
        params=parametros,
        timeout=40
    )

    resposta.raise_for_status()

    return resposta.json()


def buscar_reviews(tipo, tmdb_id):
    """Busca todas as avaliacoes de um titulo."""

    reviews = []
    ids_encontrados = set()

    pagina = 1
    total_paginas = 1

    while pagina <= total_paginas and pagina <= LIMITE_PAGINAS:

        dados = consultar(
            f"/{tipo}/{tmdb_id}/reviews",
            {"page": pagina}
        )

        total_paginas = min(
            dados.get("total_pages", 0),
            LIMITE_PAGINAS
        )

        for review in dados.get("results", []):

            id_review = review.get("id")

            if not id_review or id_review in ids_encontrados:
                continue

            ids_encontrados.add(id_review)

            author = review.get("author")
            content = review.get("content")

            rating = review.get(
                "author_details", {}
            ).get("rating")

            reviews.append({
                "author": str(author)[:100] if author else None,
                "content": str(content)[:600] if content else None,
                "rating": str(rating) if rating is not None else None
            })

        pagina += 1

        time.sleep(0.15)

    return reviews


def carregar_catalogo():
    """Carrega os filmes e series do Excel original."""

    if not ARQUIVO_ENTRADA.exists():
        raise FileNotFoundError(
            f"Arquivo nao encontrado: {ARQUIVO_ENTRADA}"
        )

    filmes = pd.read_excel(
        ARQUIVO_ENTRADA,
        sheet_name="Filmes"
    )

    series = pd.read_excel(
        ARQUIVO_ENTRADA,
        sheet_name="Series"
    )

    return filmes, series


def processar_catalogo(escritor, filmes, series):
    """Busca e exporta as avaliacoes de cada titulo."""

    catalogos = [
        ("movie", filmes, "m"),
        ("tv", series, "tv")
    ]

    total = len(filmes) + len(series)

    indice = 0
    total_reviews = 0
    total_erros = 0
    titulos_processados = set()

    for tipo, catalogo, prefixo in catalogos:

        for _, item in catalogo.iterrows():

            indice += 1

            tmdb_id = item.get("ID TMDB")

            if pd.isna(tmdb_id):
                continue

            tmdb_id = int(tmdb_id)

            chave = (tipo, tmdb_id)

            if chave in titulos_processados:
                continue

            titulos_processados.add(chave)

            nome_aba = f"{prefixo}_{tmdb_id}"

            try:

                reviews = buscar_reviews(
                    tipo,
                    tmdb_id
                )

                pd.DataFrame(
                    reviews,
                    columns=COLUNAS
                ).to_excel(
                    escritor,
                    sheet_name=nome_aba,
                    index=False
                )

                total_reviews += len(reviews)

                print(
                    f"[{indice}/{total}] "
                    f"{tipo} {tmdb_id}: "
                    f"{len(reviews)} avaliacoes"
                )

            except requests.exceptions.RequestException as erro:

                total_erros += 1

                print(
                    f"Erro no titulo {tmdb_id}: {erro}"
                )

            time.sleep(0.15)

    if not titulos_processados:
        pd.DataFrame(
            columns=COLUNAS
        ).to_excel(
            escritor,
            sheet_name="Reviews",
            index=False
        )

    return total_reviews, total_erros


def main():

    if not TOKEN:
        raise ValueError(
            "Configure a variavel de ambiente TMDB_TOKEN."
        )

    filmes, series = carregar_catalogo()

    print(f"Filmes encontrados: {len(filmes)}")
    print(f"Series encontradas: {len(series)}")

    with pd.ExcelWriter(
        ARQUIVO_SAIDA,
        engine="openpyxl"
    ) as escritor:

        total_reviews, total_erros = processar_catalogo(
            escritor,
            filmes,
            series
        )

    print("\nEXPORTACAO CONCLUIDA")
    print(f"Avaliacoes encontradas: {total_reviews}")
    print(f"Titulos com erro: {total_erros}")
    print(f"Arquivo: {ARQUIVO_SAIDA}")


if __name__ == "__main__":

    try:
        main()

    except (
        requests.exceptions.RequestException,
        ValueError,
        OSError
    ) as erro:

        print(f"Erro: {erro}")
