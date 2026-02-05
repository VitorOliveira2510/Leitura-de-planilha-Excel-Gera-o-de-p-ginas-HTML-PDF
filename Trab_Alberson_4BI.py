# ===========================================================
# PROJETO POOI - 4º BIMESTRE
# Leitura de planilha Excel + Geração de páginas HTML + PDF
# Professor: Alberson Wander Sá dos Santos
# ===========================================================

import pandas as pd                   # Leitura de planilhas Excel
from prettytable import PrettyTable   # Exibição formatada no terminal
from reportlab.pdfgen import canvas   # Criação de PDF

# Função para gerar o PDF individual do aluno
def gerar_pdf(codigo, aluno, turma, notas, media):
    try:
        nome_arquivo = f"{codigo}.pdf"
        pdf = canvas.Canvas(nome_arquivo)
        pdf.setTitle(f"Boletim - {aluno}")

        # Cabeçalho
        pdf.setFont("Helvetica-Bold", 14)
        pdf.drawString(100, 800, "Boletim Escolar - 4º Bimestre")
        pdf.setFont("Helvetica", 12)
        pdf.drawString(100, 780, f"Nome do aluno: {aluno}")
        pdf.drawString(100, 765, f"Matrícula: {codigo}")
        pdf.drawString(100, 750, f"Turma: {turma}")
        pdf.line(100, 740, 500, 740)

        # Notas
        y = 720
        pdf.setFont("Helvetica", 11)
        for disciplina, nota in notas.items():
            pdf.drawString(100, y, f"{disciplina}: {nota}")
            y -= 20

        # Média final
        pdf.line(100, y, 500, y)
        y -= 25
        pdf.setFont("Helvetica-Bold", 12)
        pdf.drawString(100, y, f"MÉDIA FINAL: {media}")
        pdf.save()
    except Exception as e:
        print(f"❌ Erro ao gerar PDF do aluno {aluno}: {e}")

# Função para gerar o HTML individual do aluno
def gerar_html(codigo, aluno, turma, notas, media):
    try:
        nome_arquivo = f"{codigo}.html"
        with open(nome_arquivo, "w", encoding="utf-8") as arquivo_html:
            conteudo = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8">
  <title>Boletim - {aluno}</title>
  <style>
    body {{
      font-family: Verdana, Geneva, Tahoma, sans-serif;
      background-color: #333435ff;
      display: flex;
      justify-content: center;
      align-items: center;
      height: 100vh;
      margin: 0;
    }}
    .container {{
      background-color: #333435ff;
      border: 2px solid #9431a8;
      border-radius: 15px;
      padding: 40px;
      box-shadow: 0 0 15px rgba(0,0,0,0.1);
      text-align: center;
      width: 80%;
      max-width: 600px;
    }}
    h2 {{
      color: white;
      margin-bottom: 20px;
    }}
    p {{
      color: white;
      font-size: 16px;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      margin-top: 20px;
      margin-bottom: 20px;
    }}
    th {{
      background-color: #9431a8;
      color: white;
      padding: 10px;
      border-radius: 6px 6px 0 0;
    }}
    td {{
      padding: 8px;
      border: 1px solid #ddd;
    }}
    .nota-baixa {{
      color: red;
      font-weight: bold;
    }}
    .nota-alta {{
      color: #9431a8;
      font-weight: bold;
    }}
    .media {{
      margin-top: 20px;
      font-size: 18px;
      font-weight: bold;
    }}
    .btn-download {{
      background-color: #9431a8;
      color: white;
      text-decoration: none;
      padding: 10px 20px;
      border-radius: 6px;
      display: inline-block;
      transition: 0.3s;
    }}
    .btn-download:hover {{
      background-color: #7a2890;
    }}
    .gif {{
      margin-top: 25px;
      width: 120px;
      height: auto;
    }}
  </style>
</head>
<body>
  <div class="container">
    <h2>Boletim do Aluno: {aluno}</h2>
    <p><b>Matrícula:</b> {codigo} | <b>Turma:</b> {turma}</p>
    <table>
      <tr><th>Disciplina</th><th>Nota</th></tr>
"""

            # Linhas da tabela (notas)
            for disciplina, nota in notas.items():
                if str(nota).replace('.', '').isdigit():
                    cor = "nota-baixa" if float(nota) < 6 else "nota-alta"
                    conteudo += f"<tr><td>{disciplina}</td><td class='{cor}'>{nota}</td></tr>"
                else:
                    conteudo += f"<tr><td>{disciplina}</td><td style='color:gray;'>NÃO INFORMADA</td></tr>"

            # Média final + GIF + botão de download
            media_formatada = media if media != "NÃO INFORMADA" else "NÃO INFORMADA"
            conteudo += f"""
    </table>
    <div class="media"><p>Média Final: {media_formatada}</p></div>
    <img id="gifResultado" class="gif" src="" alt="Resultado">
    <a class="btn-download" href="{codigo}.pdf" download>Baixar Boletim em PDF</a>
  </div>
  <script>
    var media = {media if isinstance(media, (int, float)) else 0};
    var gif = document.getElementById("gifResultado");
    if (media >= 6) {{
      gif.src = "feliz.gif";
    }}else {{
      gif.src = "triste.gif";
    }}
  </script>
</body>
</html>
"""
            arquivo_html.write(conteudo)
    except Exception as e:
        print(f"❌ Erro ao gerar HTML do aluno {aluno}: {e}")

# PROGRAMA PRINCIPAL
resp = input("Deseja iniciar o programa de leitura de planilhas? (S/N): ").upper()
if resp == "N":
  print("\nPrograma encerrado.")
elif resp != "S" and resp != "N":
  resp = input("Entrada inválida. Digite 'S' para sim ou 'N' para não: ").upper()

while resp == "S":
    try:
        print("===========================================================")
        print("  PROJETO POOI 4º BIMESTRE - LEITURA DE NOTAS E GERAÇÃO DE PÁGINAS")
        print("===========================================================\n")

        # Leitura da planilha Excel
        nome_arquivo = input("Digite o nome do arquivo Excel (ex: planilha.xlsx): ")
        dados = pd.read_excel(nome_arquivo, engine="openpyxl")

        print("Colunas encontradas na planilha:")
        print(dados.columns.tolist())

        colunas_principais = ["Código", "Aluno", "TURMA"]
        disciplinas = [col for col in dados.columns if col not in colunas_principais]

        tabela = PrettyTable()
        tabela.field_names = colunas_principais + disciplinas + ["MÉDIA"]

        for index, linha in dados.iterrows():
            codigo = str(linha["Código"])
            aluno = str(linha["Aluno"])
            turma = str(linha["TURMA"])

            notas = {}
            for disc in disciplinas:
                valor = linha[disc]
                notas[disc] = float(valor) if pd.notna(valor) else "NÃO INFORMADA"

            valores_validos = [v for v in notas.values() if isinstance(v, (int, float))]
            media = sum(valores_validos) / len(valores_validos) if valores_validos else "NÃO INFORMADA"

            linha_tabela = [codigo, aluno, turma] + [notas[disc] for disc in disciplinas] + [media]
            tabela.add_row(linha_tabela)

            gerar_html(codigo, aluno, turma, notas, media)
            gerar_pdf(codigo, aluno, turma, notas, media)

        print("\n")
        print(tabela)
        print("\nArquivos HTML e PDF gerados com sucesso!\n")

    except FileNotFoundError:
        print("❌ Erro: o arquivo Excel informado não foi encontrado.")
    except Exception as e:
        print(f"❌ Ocorreu um erro inesperado: {e}")

    resp = input("Deseja continuar enviando planilhas? (S/N): ").upper()
    if resp == "N":
        print("\nPrograma encerrado. Obrigado por usar o sistema!")
    elif resp != "S" and resp != "N":
        resp = input("Entrada inválida. Digite 'S' para sim ou 'N' para não: ").upper()