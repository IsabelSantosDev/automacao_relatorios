import os
import pandas as pd
import requests
import schedule
import time
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
import smtplib
from email.message import EmailMessage

os.makedirs("relatorios", exist_ok=True)

def gerar_relatorio():

    # criar CSV automaticamente
    if not os.path.exists("dados.csv"):
        with open("dados.csv", "w") as f:
            f.write("cliente,servico,valor\n")
            f.write("Maria,Consulta,150\n")
            f.write("João,Exame,200\n")
            f.write("Ana,Consulta,150\n")
            f.write("Carlos,Retorno,100\n")
            f.write("Juliana,Exame,200\n")

    dados = pd.read_csv("dados.csv")

    total = dados["valor"].sum()
    resumo = dados.groupby("servico")["valor"].sum()

    data = datetime.now().strftime("%Y-%m-%d")
    arquivo = f"relatorios/relatorio_{data}.xlsx"

    with pd.ExcelWriter(arquivo) as writer:
        dados.to_excel(writer, sheet_name="Dados", index=False)
        resumo.to_excel(writer, sheet_name="Resumo")

    print("Relatório criado!")
    print("Faturamento:", total)

    # gráfico
    wb = load_workbook(arquivo)
    ws = wb["Resumo"]

    chart = BarChart()
    chart.title = "Faturamento por Serviço"

    data = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row)
    labels = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)

    ws.add_chart(chart, "E5")

    wb.save(arquivo)

    # email
    email = EmailMessage()
    email["Subject"] = "Relatório diário"
    email["From"] = "nevesisa30@gmail.com"
    email["To"] = "destino@email.com"

    email.set_content("Segue o relatório automático.")

    with open(arquivo, "rb") as f:
        email.add_attachment(
            f.read(),
            maintype="application",
            subtype="xlsx",
            filename="relatorio.xlsx"
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login("isasantos.devs@gmail.com", "tdwn vgkt ddds vpwd")
        smtp.send_message(email)

    print("Email enviado!")

# agenda
schedule.every().day.at("09:00").do(gerar_relatorio)

# loop
while True:
    schedule.run_pending()

senha = os.getenv("EMAIL_SENHA")
smtp.login("email", senha)