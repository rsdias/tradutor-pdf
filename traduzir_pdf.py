"""
Tradutor de PDFs - EN para PT-BR
Uso:
    Duplo clique -> abre janela para escolher PDF ou pasta
    python traduzir_pdf.py "caminho/do/arquivo.pdf"
    python traduzir_pdf.py "pasta/com/pdfs/"
Saida: DOCX na pasta saidas/ (mesma pasta do .exe ou do script)
"""
import os
import sys
import time
import re
import fitz  # PyMuPDF

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from deep_translator import GoogleTranslator

# Pasta saidas/ sempre ao lado do executavel/script
BASE_DIR  = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
SAIDA_DIR = os.path.join(BASE_DIR, "saidas")
os.makedirs(SAIDA_DIR, exist_ok=True)

CHUNK_MAX = 4500
DELAY_REQ = 0.6
DELAY_PAG = 0.2


# -- Selecao grafica (so quando nao tem argumento na linha de comando) ----------

def escolher_alvo():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()

    resposta = messagebox.askquestion(
        "Tradutor de PDFs",
        "Deseja traduzir uma PASTA inteira?\n\n"
        "Sim  -> selecionar pasta\n"
        "Nao  -> selecionar um unico PDF",
        icon="question"
    )

    if resposta == "yes":
        alvo = filedialog.askdirectory(title="Selecione a pasta com os PDFs")
    else:
        alvo = filedialog.askopenfilename(
            title="Selecione o arquivo PDF",
            filetypes=[("Arquivos PDF", "*.pdf")]
        )

    root.destroy()
    return alvo or None


# -- Extracao de texto ---------------------------------------------------------

def eh_ruido(texto):
    t = texto.strip()
    if not t:
        return True
    if re.fullmatch(r'\d+', t):
        return True
    if len(t) < 4:
        return True
    if t.startswith('<image:'):
        return True
    return False


def extrair_blocos(doc_path):
    with open(doc_path, "rb") as f:
        dados = f.read()
    doc = fitz.open(stream=dados, filetype="pdf")
    paginas = []
    for num_pag in range(doc.page_count):
        pag = doc[num_pag]
        blocos = pag.get_text("blocks", sort=True)
        textos = []
        for b in blocos:
            txt = b[4].strip()
            if eh_ruido(txt):
                continue
            txt = re.sub(r'-\n', '', txt)
            txt = re.sub(r'\n(?=[a-z])', ' ', txt)
            txt = txt.replace('\n', ' ').strip()
            if txt:
                textos.append(txt)
        paginas.append(textos)
    doc.close()
    return paginas


# -- Chunking -----------------------------------------------------------------

def agrupar_em_chunks(blocos, max_chars=CHUNK_MAX):
    chunks = []
    atual = []
    atual_len = 0
    for bloco in blocos:
        if len(bloco) > max_chars:
            sentencas = re.split(r'(?<=[.!?])\s+', bloco)
            for s in sentencas:
                if atual_len + len(s) + 1 > max_chars and atual:
                    chunks.append(" ".join(atual))
                    atual, atual_len = [], 0
                atual.append(s)
                atual_len += len(s) + 1
        else:
            if atual_len + len(bloco) + 2 > max_chars and atual:
                chunks.append(" ".join(atual))
                atual, atual_len = [], 0
            atual.append(bloco)
            atual_len += len(bloco) + 2
    if atual:
        chunks.append(" ".join(atual))
    return chunks


# -- Traducao -----------------------------------------------------------------

translator = GoogleTranslator(source="en", target="pt")


def traduzir_chunk(texto, tentativas=3):
    for i in range(tentativas):
        try:
            resultado = translator.translate(texto)
            time.sleep(DELAY_REQ)
            return resultado or texto
        except Exception as e:
            if i < tentativas - 1:
                print(f"    [retry {i+1}] {e}")
                time.sleep(2 * (i + 1))
            else:
                print(f"    [falha] mantendo original: {e}")
                return texto


def traduzir_blocos_pagina(blocos):
    if not blocos:
        return []
    chunks = agrupar_em_chunks(blocos)
    return [traduzir_chunk(chunk) for chunk in chunks]


# -- Saida DOCX ---------------------------------------------------------------

def salvar_docx(titulo, paginas_traduzidas, caminho_saida):
    doc = Document()
    t = doc.add_heading(titulo, level=1)
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for num_pag, textos in enumerate(paginas_traduzidas, start=1):
        if not textos:
            continue
        doc.add_paragraph(f"-- Pagina {num_pag} --").runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        for txt in textos:
            p = doc.add_paragraph(txt)
            p.style.font.size = Pt(11)
    doc.save(caminho_saida)


# -- Pipeline principal -------------------------------------------------------

def processar_pdf(pdf_path):
    nome = os.path.splitext(os.path.basename(pdf_path))[0]
    saida = os.path.join(SAIDA_DIR, nome + "_PT-BR.docx")

    if os.path.exists(saida):
        print(f"  [pula] ja existe: {os.path.basename(saida)}")
        return

    print(f"\n{'='*60}")
    print(f"Arquivo : {os.path.basename(pdf_path)}")

    paginas = extrair_blocos(pdf_path)
    total_pags = len(paginas)
    total_blocos = sum(len(p) for p in paginas)
    print(f"Paginas : {total_pags}  |  Blocos de texto: {total_blocos}")

    paginas_traduzidas = []
    for i, blocos in enumerate(paginas, start=1):
        print(f"  [{i:>3}/{total_pags}] {len(blocos)} blocos...", end=" ", flush=True)
        if blocos:
            traduzidos = traduzir_blocos_pagina(blocos)
            paginas_traduzidas.append(traduzidos)
            print("ok")
        else:
            paginas_traduzidas.append([])
            print("vazia")
        time.sleep(DELAY_PAG)

    salvar_docx(nome, paginas_traduzidas, saida)
    print(f"Salvo   : {saida}")


def main():
    if len(sys.argv) >= 2:
        alvo = sys.argv[1]
    else:
        alvo = escolher_alvo()
        if not alvo:
            print("Nenhum arquivo ou pasta selecionado. Encerrando.")
            input("\nPressione Enter para fechar...")
            sys.exit(0)

    if os.path.isdir(alvo):
        pdfs = sorted(f for f in os.listdir(alvo) if f.lower().endswith(".pdf"))
        print(f"{len(pdfs)} PDFs encontrados em {alvo}")
        for pdf in pdfs:
            processar_pdf(os.path.join(alvo, pdf))
    elif os.path.isfile(alvo):
        processar_pdf(alvo)
    else:
        print(f"Nao encontrado: {alvo}")
        input("\nPressione Enter para fechar...")
        sys.exit(1)

    print(f"\nConcluido! Arquivos em: {SAIDA_DIR}")
    input("\nPressione Enter para fechar...")


if __name__ == "__main__":
    main()
