# ============================================================
# PROJETO 1 — Price Scraper + Excel
# Coleta preços de produtos e salva em Excel automaticamente
# ============================================================
# Bibliotecas necessárias:
#   pip install requests beautifulsoup4 openpyxl lxml
# ============================================================

import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
import time
import random

# ── CONFIGURAÇÕES ──────────────────────────────────────────
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}

ARQUIVO_EXCEL = "precos_produtos.xlsx"

# ── PRODUTOS PARA MONITORAR (exemplo com Books to Scrape) ──
# Books to Scrape é um site FEITO para praticar scraping.
# Você pode trocar pelas URLs de qualquer loja depois.
URLS_PARA_MONITORAR = [
    "https://books.toscrape.com/catalogue/a-light-in-the-attic_1000/index.html",
    "https://books.toscrape.com/catalogue/tipping-the-velvet_999/index.html",
    "https://books.toscrape.com/catalogue/soumission_998/index.html",
    "https://books.toscrape.com/catalogue/sharp-objects_997/index.html",
    "https://books.toscrape.com/catalogue/sapiens-a-brief-history-of-humankind_996/index.html",
]

# ── FUNÇÃO: coletar dados de um produto ────────────────────
def coletar_produto(url):
    """
    Acessa a URL e extrai: nome, preço, disponibilidade e avaliação.
    Retorna um dicionário com os dados ou None se falhar.
    """
    try:
        # Aguarda um tempo aleatório para não sobrecarregar o servidor
        time.sleep(random.uniform(1.0, 2.5))

        resposta = requests.get(url, headers=HEADERS, timeout=10)
        resposta.raise_for_status()  # Lança erro se status != 200

        soup = BeautifulSoup(resposta.text, "lxml")

        # Extrai o nome do produto
        nome = soup.find("h1").get_text(strip=True)

        # Extrai o preço (remove o símbolo £ e converte para float)
        preco_texto = soup.find("p", class_="price_color").get_text(strip=True)
        preco = float(preco_texto.replace("£", "").replace("Â", "").strip())

        # Extrai disponibilidade
        disponibilidade = soup.find("p", class_="availability").get_text(strip=True)

        # Extrai avaliação (ex: "Three" → 3 estrelas)
        avaliacao_classe = soup.find("p", class_="star-rating")["class"][1]
        mapa_avaliacao = {
            "One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5
        }
        avaliacao = mapa_avaliacao.get(avaliacao_classe, 0)

        print(f"  ✓ {nome[:40]:<40} £{preco:.2f}  {'⭐' * avaliacao}")

        return {
            "nome": nome,
            "preco": preco,
            "disponibilidade": disponibilidade,
            "avaliacao": avaliacao,
            "url": url,
            "data_coleta": datetime.now().strftime("%d/%m/%Y %H:%M"),
        }

    except Exception as e:
        print(f"  ✗ Erro ao acessar {url[:50]} → {e}")
        return None


# ── FUNÇÃO: salvar em Excel com formatação ─────────────────
def salvar_excel(produtos, arquivo):
    """
    Recebe lista de dicionários e salva em Excel formatado.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Preços Coletados"

    # ── Cores ──
    COR_CABECALHO   = "1A2B4A"   # Azul escuro
    COR_LINHA_PAR   = "EBF4FB"   # Azul bem claro
    COR_LINHA_IMPAR = "FFFFFF"   # Branco
    COR_TITULO      = "FFFFFF"   # Branco

    # ── Cabeçalho ──
    colunas = ["Produto", "Preço (£)", "Disponibilidade", "Avaliação", "URL", "Data Coleta"]
    larguras = [45, 12, 18, 12, 50, 18]

    for col_idx, (titulo, largura) in enumerate(zip(colunas, larguras), start=1):
        celula = ws.cell(row=1, column=col_idx, value=titulo)
        celula.font      = Font(bold=True, color=COR_TITULO, size=11)
        celula.fill      = PatternFill("solid", fgColor=COR_CABECALHO)
        celula.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[celula.column_letter].width = largura

    ws.row_dimensions[1].height = 22

    # ── Linhas de dados ──
    for row_idx, produto in enumerate(produtos, start=2):
        cor_linha = COR_LINHA_PAR if row_idx % 2 == 0 else COR_LINHA_IMPAR
        fill = PatternFill("solid", fgColor=cor_linha)

        estrelas = "⭐" * produto["avaliacao"]

        valores = [
            produto["nome"],
            produto["preco"],
            produto["disponibilidade"],
            estrelas,
            produto["url"],
            produto["data_coleta"],
        ]

        for col_idx, valor in enumerate(valores, start=1):
            celula = ws.cell(row=row_idx, column=col_idx, value=valor)
            celula.fill      = fill
            celula.alignment = Alignment(vertical="center", wrap_text=(col_idx == 1))

        ws.row_dimensions[row_idx].height = 18

    # ── Linha de resumo ──
    ultima_linha = len(produtos) + 3
    precos = [p["preco"] for p in produtos]

    ws.cell(row=ultima_linha,     column=1, value="RESUMO").font = Font(bold=True, size=11)
    ws.cell(row=ultima_linha + 1, column=1, value="Total de produtos:").font = Font(bold=True)
    ws.cell(row=ultima_linha + 1, column=2, value=len(produtos))
    ws.cell(row=ultima_linha + 2, column=1, value="Preço médio:").font = Font(bold=True)
    ws.cell(row=ultima_linha + 2, column=2, value=round(sum(precos) / len(precos), 2))
    ws.cell(row=ultima_linha + 3, column=1, value="Mais barato:").font = Font(bold=True)
    ws.cell(row=ultima_linha + 3, column=2, value=min(precos))
    ws.cell(row=ultima_linha + 4, column=1, value="Mais caro:").font = Font(bold=True)
    ws.cell(row=ultima_linha + 4, column=2, value=max(precos))

    # ── Congela a primeira linha ──
    ws.freeze_panes = "A2"

    wb.save(arquivo)
    print(f"\n  Arquivo salvo: {arquivo}")


# ── FUNÇÃO PRINCIPAL ───────────────────────────────────────
def main():
    print("=" * 60)
    print("  PRICE SCRAPER — Coletando preços...")
    print(f"  Início: {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")
    print("=" * 60)

    produtos = []

    for i, url in enumerate(URLS_PARA_MONITORAR, start=1):
        print(f"\n[{i}/{len(URLS_PARA_MONITORAR)}] Coletando...")
        dados = coletar_produto(url)
        if dados:
             produtos.append(dados)

    print("\n" + "=" * 60)
    print(f"  Coletados com sucesso: {len(produtos)} produto(s)")
    print("=" * 60)

    if produtos:
        salvar_excel(produtos, ARQUIVO_EXCEL)
        print(f"  Relatório gerado: {ARQUIVO_EXCEL}")
    else:
        print("  Nenhum produto coletado. Verifique a conexão.")

    print("\n  Concluído!")


if __name__ == "__main__":
    main()