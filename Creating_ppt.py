#pip install pandas python-pptx

import pandas as pd
from pptx import Presentation

# Caminho para o template existente
template_path = r"C:\teste\template.pptx"
ppt = Presentation(template_path)

# Lê a aba "Produtos" da planilha Vendas.xlsx
df = pd.read_excel("Vendas.xlsx", sheet_name="Vendedor", skiprows=1)

# Usa o segundo layout do template (geralmente título e conteúdo)
layout = ppt.slide_layouts[6]

# Lista de títulos alternados
titulos = ["Dado que", "Quando", "Então"]
titulo_index = 0

# Gera um slide para cada célula, alternando pelas colunas em cada linha
for i, row in df.iterrows():
    for col in df.columns:
        slide = ppt.slides.add_slide(layout)
        title = slide.shapes.title
        content = slide.placeholders[1]

        # Define o título alternado
        titulo_atual = titulos[titulo_index % len(titulos)]
        title.text = f"{titulo_atual}"
        content.text = f"{row[col]}"

        titulo_index += 1

# Salva o arquivo gerado
ppt.save(r"C:\teste\apresentacao_gerada.pptx")