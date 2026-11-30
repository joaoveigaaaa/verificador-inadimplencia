from datetime import datetime
from email.message import EmailMessage
import os
import smtplib
import urllib.parse
from dotenv import load_dotenv
import pandas as pd
from sqlalchemy import create_engine

load_dotenv()

DB_SERVER = os.getenv("DB_SERVER")
DB_DATABASE = os.getenv("DB_DATABASE")
DB_USERNAME = os.getenv("DB_USERNAME")
DB_PASSWORD = os.getenv("DB_PASSWORD")
DB_VIEW = os.getenv("DB_VIEW")

SMTP_SERVER = os.getenv("SMTP_SERVER")
SMTP_PORT = int(os.getenv("SMTP_PORT", 465))
EMAIL_REMETENTE = os.getenv("EMAIL_REMETENTE")
SENHA_EMAIL = os.getenv("SENHA_EMAIL")
EMAIL_GESTOR = os.getenv("EMAIL_GESTOR")


def buscar_inadimplentes():
  params = urllib.parse.quote_plus(
      "DRIVER={ODBC Driver 18 for SQL Server};"
      f"SERVER={DB_SERVER};"
      f"DATABASE={DB_DATABASE};"
      f"UID={DB_USERNAME};"
      f"PWD={DB_PASSWORD};"
      "TrustServerCertificate=yes;"
  )
  engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}")

  query = (
      f"SELECT * FROM {DB_VIEW}"  # busca todas as colunas da view dos inadimplentes
  )
  df = pd.read_sql_query(query, engine)
  return df


def enviar_relatorio_gestor(df):
  hoje_email = datetime.now().strftime("%d/%m/%Y")
  hoje_arquivo = datetime.now().strftime("%Y-%m-%d")
  arquivo_excel = f"relatorio_inadimplentes_{hoje_arquivo}.xlsx"

  df.to_excel(
      arquivo_excel, index=False
  )  # salva a planilha com todos os dados dos clientes

  total_divida = (
      df["valor"].sum() if "valor" in df.columns else 0
  )  # faz o cálculo total
  qtd_clientes = df["cnpj"].nunique() if "cnpj" in df.columns else len(df)
  qtd_titulos = len(df)

  resumo_clientes = (  # tabela resumida com as informações de cada cliente
      df.groupby(["cnpj", "cliente"])
      .agg(
          titulos=("nf_cte", "count"),
          valor_total=("valor", "sum"),
          maior_atraso=("dias_atraso", "max"),
      )
      .reset_index()
      .sort_values(by="valor_total", ascending=False)
  )

  linhas_texto = ""  # cria uma variável para armazenar as linhas do resumo dos clientes inadimplentes
  for _, row in resumo_clientes.iterrows():
    linhas_texto += (
        f"- {row['cliente']} (CNPJ: {row['cnpj']}) | "
        f"Títulos: {row['titulos']} | "
        f"Maior atraso: {row['maior_atraso']} dias | "
        f"Total: R$ {row['valor_total']:,.2f}\n"
    )

  corpo_email = (  # mensagem do email com o resumo dos clientes inadimplentes
      "Bom dia,\n\nSegue o levantamento atualizado de clientes inadimplentes"
      f" ({hoje_email}):\n\n• Total de Clientes Inadimplentes:"
      f" {qtd_clientes}\n• Quantidade de Títulos Vencidos: {qtd_titulos}\n•"
      f" Valor Total em Aberto: R$ {total_divida:,.2f}\n\n--- RESUMO POR"
      f" CLIENTE ---\n{linhas_texto}\nA relação completa com todos os"
      " documentos, datas de vencimento e detalhes segue na planilha em"
      " anexo.\n\nAtenciosamente,\nAutomação Financeira / Operacional"
  )

  msg = EmailMessage()
  msg["Subject"] = f"Relatório de Inadimplentes - {hoje_email}"
  msg["From"] = EMAIL_REMETENTE
  msg["To"] = EMAIL_GESTOR
  msg.set_content(corpo_email)

  with open(
      arquivo_excel, "rb"
  ) as f:  # anexa o arquivo excel com o relatório de inadimplentes ao email
    msg.add_attachment(
        f.read(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=arquivo_excel,
    )

  with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as smtp:
    smtp.login(EMAIL_REMETENTE, SENHA_EMAIL)
    smtp.send_message(msg)

  if os.path.exists(arquivo_excel):
    os.remove(arquivo_excel)  # remove o arquivo excel após o envio do email

  print(
      f"Relatório enviado com sucesso para {EMAIL_GESTOR} e arquivo"
      f" {arquivo_excel} removido."
  )


if __name__ == "__main__":
  df_inadimplentes = buscar_inadimplentes()

  if df_inadimplentes.empty:
    print("Não há clientes inadimplentes no momento.")
  else:
    enviar_relatorio_gestor(df_inadimplentes)