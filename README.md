# Automação de Relatório de Inadimplência 

Script em Python desenvolvido para automatizar o monitoramento diário de títulos vencidos extraídos do banco de dados SQL Server do ERP Rodopar, consolidando os indicadores por cliente e enviando um relatório executivo com planilha detalhada por e-mail para a gestão.

## Funcionalidades

- **Extração de Dados:** Conexão segura via ODBC com o SQL Server para consulta direta a uma View de inadimplência operacional.
- **Tratamento e Consolidação:** Agrupamento de títulos por cliente (CNPJ e Razão Social) utilizando `pandas`, calculando quantidade de documentos em aberto, maior tempo de atraso (em dias) e saldo devedor total.
- **Geração de Planilha:** Exportação automática dos registros detalhados para um arquivo Excel (`.xlsx`) formatado com a data da execução.
- **Notificação Automática:** Envio de e-mail via SMTP (SSL) contendo um resumo gerencial no corpo da mensagem e a planilha completa em anexo, removendo o arquivo temporário do disco após o envio.
- **Segurança de Credenciais:** Gerenciamento de parâmetros sensíveis (banco de dados e servidor de e-mail) isolados em variáveis de ambiente (`.env`).

## Tecnologias Utilizadas

- **Python 3**
- **Pandas & OpenPyXL** (manipulação de dados e exportação para Excel)
- **SQLAlchemy & PyODBC** (conexão com Microsoft SQL Server)
- **Python-Dotenv** (carregamento de variáveis de ambiente)
- **Smtplib & Email** (montagem e envio de e-mails com anexos)
