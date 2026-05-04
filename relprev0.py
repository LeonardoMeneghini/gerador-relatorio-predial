import os
import csv
from datetime import datetime
from docx import Document
from docx.shared import Inches
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# -----------------------------
# FUNÇÕES AUXILIARES
# -----------------------------

def add_page_number(paragraph):
    run = paragraph.add_run()

    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.text = "PAGE"

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')

    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)


def add_toc(paragraph):
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.text = 'TOC \\o "1-3" \\h \\z \\u'

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')

    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')

    paragraph._p.append(fldChar)
    paragraph._p.append(instrText)
    paragraph._p.append(fldChar2)
    paragraph._p.append(fldChar3)


# -----------------------------
# CONFIGURAÇÕES
# -----------------------------

base_dir = "relatorios_jaragua"
imagens_dir = "imagens"  # pasta com imagens
responsavel = "NOME DO RESPONSÁVEL"

os.makedirs(base_dir, exist_ok=True)

itens_csv = []

# Lista de imagens disponíveis
lista_imagens = []
if os.path.exists(imagens_dir):
    lista_imagens = [os.path.join(imagens_dir, f) for f in os.listdir(imagens_dir)]

# -----------------------------
# LOOP PRINCIPAL
# -----------------------------

for i in range(31):
    numero = f"{i:03d}"
    nome_base = f"RELATORIO INTERNO ED JARAGUA_{numero}-2026"

    pasta = os.path.join(base_dir, nome_base)
    os.makedirs(pasta, exist_ok=True)

    subpasta = os.path.join(pasta, f"ref_{nome_base}")
    os.makedirs(subpasta, exist_ok=True)

    doc = Document()

    # -----------------------------
    # RODAPÉ COM NUMERAÇÃO
    # -----------------------------
    section = doc.sections[0]
    footer = section.footer
    p_footer = footer.paragraphs[0]
    p_footer.text = "Página "
    add_page_number(p_footer)

    # -----------------------------
    # TÍTULO
    # -----------------------------
    doc.add_heading(nome_base, level=1)

    # Data e responsável
    data_atual = datetime.now().strftime("%d/%m/%Y")
    doc.add_paragraph(f"Data: {data_atual}")
    doc.add_paragraph(f"Responsável: {responsavel}")

    # -----------------------------
    # SUMÁRIO
    # -----------------------------
    doc.add_paragraph("Sumário", style="Heading 1")
    p = doc.add_paragraph()
    add_toc(p)

    doc.add_page_break()

    # -----------------------------
    # SEÇÕES
    # -----------------------------
    secoes = [
        "1. Identificação do Objeto",
        "2. Contextualização e apontamentos",
        "3. Fundamentação técnica",
        "4. Justificativa da Intervenção",
        "5. Recomendações Técnicas",
        "6. Considerações Finais",
        "7. Referências"
    ]

    for secao in secoes:
        doc.add_heading(secao, level=2)

        if secao.startswith("2."):
            tabela = doc.add_table(rows=3, cols=3)

            # Cabeçalho
            tabela.cell(0, 0).text = "N"
            tabela.cell(0, 1).text = "Descrição"
            tabela.cell(0, 2).text = "Evidência"

            # Preencher linhas
            for linha in range(1, 3):
                tabela.cell(linha, 0).text = str(linha)
                tabela.cell(linha, 1).text = ""

                # Inserir imagem se houver
                if lista_imagens:
                    img_path = lista_imagens[(linha - 1) % len(lista_imagens)]
                    paragraph = tabela.cell(linha, 2).paragraphs[0]
                    run = paragraph.add_run()
                    run.add_picture(img_path, width=Inches(2))

        else:
            doc.add_paragraph("")

    # -----------------------------
    # SALVAR DOC
    # -----------------------------
    caminho_doc = os.path.join(pasta, f"{nome_base}.docx")
    doc.save(caminho_doc)

    itens_csv.append([nome_base, ""])

# -----------------------------
# CSV FINAL
# -----------------------------
csv_path = os.path.join(base_dir, "controle_relatorios.csv")

with open(csv_path, "w", newline="", encoding="utf-8") as f:
    writer = csv.writer(f)
    writer.writerow(["Item", "Assunto"])
    writer.writerows(itens_csv)

print("Relatórios completos gerados com sucesso!")