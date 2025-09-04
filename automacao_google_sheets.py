#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Automação de Planilhas do Google Sheets

Este script automatiza tarefas relacionadas a planilhas do Google Sheets, como:
- Leitura e escrita de dados
- Formatação automática
- Geração de gráficos
- Envio de notificações baseadas em dados

Requer autenticação com a API do Google Sheets.
"""

import os
import sys
import time
import logging
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import matplotlib.pyplot as plt
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
import smtplib
import configparser

# Configuração de logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    filename='google_sheets_log.txt',
    filemode='a'
)

# Classe para autenticação e manipulação do Google Sheets
class GoogleSheetsAutomacao:
    def __init__(self, arquivo_credenciais='credentials.json'):
        """Inicializa a conexão com a API do Google Sheets"""
        # Verifica se o arquivo de credenciais existe
        if not os.path.exists(arquivo_credenciais):
            print(f"Arquivo de credenciais '{arquivo_credenciais}' não encontrado.")
            print("Por favor, siga as instruções abaixo para criar suas credenciais:")
            print("1. Acesse https://console.cloud.google.com/")
            print("2. Crie um novo projeto")
            print("3. Ative a API do Google Sheets e Google Drive")
            print("4. Crie uma conta de serviço e baixe o arquivo JSON de credenciais")
            print("5. Renomeie o arquivo para 'credentials.json' e coloque-o na mesma pasta deste script")
            print("6. Compartilhe sua planilha com o e-mail da conta de serviço")
            sys.exit(1)
        
        # Define o escopo da API
        self.scope = [
            'https://spreadsheets.google.com/feeds',
            'https://www.googleapis.com/auth/drive'
        ]
        
        try:
            # Autentica com as credenciais
            self.credenciais = ServiceAccountCredentials.from_json_keyfile_name(arquivo_credenciais, self.scope)
            self.cliente = gspread.authorize(self.credenciais)
            logging.info("Autenticação com Google Sheets realizada com sucesso")
        except Exception as e:
            logging.error(f"Erro na autenticação: {str(e)}")
            print(f"Erro na autenticação: {str(e)}")
            sys.exit(1)
    
    def abrir_planilha(self, nome_planilha):
        """Abre uma planilha pelo nome"""
        try:
            planilha = self.cliente.open(nome_planilha)
            logging.info(f"Planilha '{nome_planilha}' aberta com sucesso")
            return planilha
        except Exception as e:
            logging.error(f"Erro ao abrir planilha '{nome_planilha}': {str(e)}")
            print(f"Erro ao abrir planilha: {str(e)}")
            return None
    
    def abrir_planilha_por_url(self, url):
        """Abre uma planilha pela URL"""
        try:
            planilha = self.cliente.open_by_url(url)
            logging.info(f"Planilha aberta por URL com sucesso")
            return planilha
        except Exception as e:
            logging.error(f"Erro ao abrir planilha por URL: {str(e)}")
            print(f"Erro ao abrir planilha: {str(e)}")
            return None
    
    def abrir_planilha_por_key(self, key):
        """Abre uma planilha pela chave"""
        try:
            planilha = self.cliente.open_by_key(key)
            logging.info(f"Planilha aberta por chave com sucesso")
            return planilha
        except Exception as e:
            logging.error(f"Erro ao abrir planilha por chave: {str(e)}")
            print(f"Erro ao abrir planilha: {str(e)}")
            return None
    
    def ler_aba(self, planilha, nome_aba):
        """Lê os dados de uma aba específica"""
        try:
            aba = planilha.worksheet(nome_aba)
            dados = aba.get_all_records()
            logging.info(f"Dados da aba '{nome_aba}' lidos com sucesso")
            return dados
        except Exception as e:
            logging.error(f"Erro ao ler aba '{nome_aba}': {str(e)}")
            print(f"Erro ao ler aba: {str(e)}")
            return []
    
    def escrever_dados(self, planilha, nome_aba, dados, inicio='A1'):
        """Escreve dados em uma aba específica"""
        try:
            aba = planilha.worksheet(nome_aba)
            aba.update(inicio, dados)
            logging.info(f"Dados escritos na aba '{nome_aba}' com sucesso")
            return True
        except Exception as e:
            logging.error(f"Erro ao escrever na aba '{nome_aba}': {str(e)}")
            print(f"Erro ao escrever na aba: {str(e)}")
            return False
    
    def adicionar_aba(self, planilha, nome_aba):
        """Adiciona uma nova aba à planilha"""
        try:
            # Verifica se a aba já existe
            try:
                aba_existente = planilha.worksheet(nome_aba)
                logging.info(f"Aba '{nome_aba}' já existe")
                return aba_existente
            except:
                # Se não existir, cria uma nova
                nova_aba = planilha.add_worksheet(title=nome_aba, rows=1000, cols=26)
                logging.info(f"Aba '{nome_aba}' criada com sucesso")
                return nova_aba
        except Exception as e:
            logging.error(f"Erro ao adicionar aba '{nome_aba}': {str(e)}")
            print(f"Erro ao adicionar aba: {str(e)}")
            return None
    
    def formatar_celula(self, aba, celula, formatacao):
        """Formata uma célula específica"""
        try:
            aba.format(celula, formatacao)
            logging.info(f"Célula {celula} formatada com sucesso")
            return True
        except Exception as e:
            logging.error(f"Erro ao formatar célula {celula}: {str(e)}")
            print(f"Erro ao formatar célula: {str(e)}")
            return False
    
    def criar_grafico(self, dados, tipo='barra', titulo='Gráfico', nome_arquivo='grafico.png'):
        """Cria um gráfico com base nos dados"""
        try:
            plt.figure(figsize=(10, 6))
            
            if tipo == 'barra':
                plt.bar(dados['categorias'], dados['valores'], color='skyblue')
            elif tipo == 'linha':
                plt.plot(dados['categorias'], dados['valores'], marker='o', linestyle='-')
            elif tipo == 'pizza':
                plt.pie(dados['valores'], labels=dados['categorias'], autopct='%1.1f%%', startangle=90)
                plt.axis('equal')
            
            plt.title(titulo)
            plt.tight_layout()
            plt.savefig(nome_arquivo)
            plt.close()
            
            logging.info(f"Gráfico '{nome_arquivo}' criado com sucesso")
            return nome_arquivo
        except Exception as e:
            logging.error(f"Erro ao criar gráfico: {str(e)}")
            print(f"Erro ao criar gráfico: {str(e)}")
            return None


# Classe para enviar notificações por e-mail
class NotificadorEmail:
    def __init__(self, config_file='email_config.ini'):
        self.config = configparser.ConfigParser()
        
        # Verifica se o arquivo de configuração existe
        if os.path.exists(config_file):
            self.config.read(config_file)
        else:
            # Cria um arquivo de configuração padrão
            self.config['SMTP'] = {
                'servidor': 'smtp.gmail.com',
                'porta': '587',
                'email': 'seu_email@gmail.com',
                'senha': 'sua_senha_ou_token',
                'usar_tls': 'True'
            }
            
            self.config['Destinatarios'] = {
                'emails': 'destinatario1@email.com, destinatario2@email.com'
            }
            
            with open(config_file, 'w') as f:
                self.config.write(f)
            
            print(f"Arquivo de configuração '{config_file}' criado.")
            print("Por favor, edite-o com suas informações de e-mail antes de continuar.")
    
    def enviar_email(self, assunto, corpo, imagens=None):
        """Envia um e-mail com imagens incorporadas"""
        # Configurações do servidor SMTP
        servidor = self.config['SMTP']['servidor']
        porta = int(self.config['SMTP']['porta'])
        email = self.config['SMTP']['email']
        senha = self.config['SMTP']['senha']
        usar_tls = self.config['SMTP'].getboolean('usar_tls')
        
        # Lista de destinatários
        destinatarios = [email.strip() for email in self.config['Destinatarios']['emails'].split(',')]
        
        # Cria a mensagem
        mensagem = MIMEMultipart('related')
        mensagem['From'] = email
        mensagem['To'] = ", ".join(destinatarios)
        mensagem['Subject'] = assunto
        
        # Adiciona o corpo da mensagem em HTML
        corpo_html = MIMEText(corpo, 'html')
        mensagem.attach(corpo_html)
        
        # Adiciona imagens incorporadas
        if imagens:
            for i, imagem_path in enumerate(imagens):
                if os.path.exists(imagem_path):
                    with open(imagem_path, 'rb') as img_file:
                        img = MIMEImage(img_file.read())
                        img.add_header('Content-ID', f'<imagem{i}>')
                        mensagem.attach(img)
        
        try:
            # Conecta ao servidor SMTP
            servidor_smtp = smtplib.SMTP(servidor, porta)
            
            if usar_tls:
                servidor_smtp.starttls()
            
            # Login
            servidor_smtp.login(email, senha)
            
            # Envia o e-mail
            texto = mensagem.as_string()
            servidor_smtp.sendmail(email, destinatarios, texto)
            
            # Fecha a conexão
            servidor_smtp.quit()
            
            logging.info(f"E-mail enviado com sucesso para {', '.join(destinatarios)}")
            return True, "E-mail enviado com sucesso!"
        
        except Exception as e:
            erro = f"Erro ao enviar e-mail: {str(e)}"
            logging.error(erro)
            return False, erro


# Classe para automação de tarefas específicas
class AutomacaoTarefas:
    def __init__(self):
        self.sheets = GoogleSheetsAutomacao()
        self.notificador = NotificadorEmail()
    
    def atualizar_dados_vendas(self, planilha_id, dados_vendas):
        """Atualiza os dados de vendas na planilha"""
        planilha = self.sheets.abrir_planilha_por_key(planilha_id)
        if not planilha:
            return False
        
        # Formata os dados para inserção
        dados_formatados = [
            ['Data', 'Produto', 'Quantidade', 'Valor Unitário', 'Valor Total']
        ]
        
        for venda in dados_vendas:
            valor_total = venda['quantidade'] * venda['valor_unitario']
            dados_formatados.append([
                venda['data'],
                venda['produto'],
                venda['quantidade'],
                venda['valor_unitario'],
                valor_total
            ])
        
        # Atualiza a aba de vendas
        resultado = self.sheets.escrever_dados(planilha, 'Vendas', dados_formatados)
        
        return resultado
    
    def gerar_relatorio_mensal(self, planilha_id, mes, ano):
        """Gera um relatório mensal de vendas"""
        planilha = self.sheets.abrir_planilha_por_key(planilha_id)
        if not planilha:
            return False
        
        # Lê os dados da aba de vendas
        dados_vendas = self.sheets.ler_aba(planilha, 'Vendas')
        if not dados_vendas:
            return False
        
        # Filtra os dados pelo mês e ano
        vendas_filtradas = []
        for venda in dados_vendas:
            data_venda = datetime.strptime(venda['Data'], '%d/%m/%Y')
            if data_venda.month == mes and data_venda.year == ano:
                vendas_filtradas.append(venda)
        
        # Cria um DataFrame com os dados filtrados
        df_vendas = pd.DataFrame(vendas_filtradas)
        
        # Cria a aba do relatório mensal
        nome_aba = f"Relatório {mes:02d}-{ano}"
        aba_relatorio = self.sheets.adicionar_aba(planilha, nome_aba)
        
        if not aba_relatorio:
            return False
        
        # Prepara os dados do relatório
        total_vendas = len(df_vendas)
        receita_total = df_vendas['Valor Total'].sum() if 'Valor Total' in df_vendas.columns else 0
        
        # Agrupa por produto
        if not df_vendas.empty and 'Produto' in df_vendas.columns:
            vendas_por_produto = df_vendas.groupby('Produto')['Quantidade'].sum().reset_index()
            vendas_por_produto = vendas_por_produto.sort_values('Quantidade', ascending=False)
            
            # Cria gráfico de vendas por produto
            dados_grafico = {
                'categorias': vendas_por_produto['Produto'].tolist(),
                'valores': vendas_por_produto['Quantidade'].tolist()
            }
            
            nome_grafico = f"vendas_por_produto_{mes:02d}_{ano}.png"
            self.sheets.criar_grafico(dados_grafico, 'barra', f"Vendas por Produto - {mes:02d}/{ano}", nome_grafico)
            
            # Prepara os dados para a planilha
            dados_relatorio = [
                [f"Relatório de Vendas - {mes:02d}/{ano}", "", ""],
                ["", "", ""],
                ["Métricas Gerais", "", ""],
                ["Total de Vendas", total_vendas, ""],
                ["Receita Total", f"R$ {receita_total:.2f}", ""],
                ["", "", ""],
                ["Vendas por Produto", "", ""],
            ]
            
            # Adiciona os dados de vendas por produto
            for _, row in vendas_por_produto.iterrows():
                dados_relatorio.append([row['Produto'], row['Quantidade'], ""])
            
            # Escreve os dados na aba do relatório
            self.sheets.escrever_dados(planilha, nome_aba, dados_relatorio)
            
            # Envia notificação por e-mail
            self.enviar_notificacao_relatorio(mes, ano, total_vendas, receita_total, nome_grafico)
            
            return True
        
        return False
    
    def enviar_notificacao_relatorio(self, mes, ano, total_vendas, receita_total, nome_grafico):
        """Envia uma notificação por e-mail com o relatório"""
        assunto = f"Relatório de Vendas - {mes:02d}/{ano}"
        
        corpo = f"""
        <html>
        <head>
            <style>
                body {{ font-family: Arial, sans-serif; }}
                .container {{ padding: 20px; }}
                .header {{ background-color: #4285f4; color: white; padding: 10px; text-align: center; }}
                .content {{ margin-top: 20px; }}
                .metric {{ margin-bottom: 10px; }}
                .metric-name {{ font-weight: bold; }}
                .metric-value {{ color: #4285f4; }}
                .footer {{ margin-top: 30px; font-size: 12px; color: #666; }}
            </style>
        </head>
        <body>
            <div class="container">
                <div class="header">
                    <h2>Relatório de Vendas - {mes:02d}/{ano}</h2>
                </div>
                <div class="content">
                    <p>Prezado(a),</p>
                    <p>Segue o relatório mensal de vendas:</p>
                    
                    <div class="metric">
                        <span class="metric-name">Total de Vendas:</span> 
                        <span class="metric-value">{total_vendas}</span>
                    </div>
                    
                    <div class="metric">
                        <span class="metric-name">Receita Total:</span> 
                        <span class="metric-value">R$ {receita_total:.2f}</span>
                    </div>
                    
                    <p>Abaixo está o gráfico de vendas por produto:</p>
                    <img src="cid:imagem0" alt="Gráfico de Vendas por Produto" style="max-width: 100%;">
                    
                    <p>Para mais detalhes, acesse a planilha completa.</p>
                </div>
                <div class="footer">
                    <p>Este é um e-mail automático, por favor não responda.</p>
                    <p>© {ano} Sistema de Automação de Planilhas</p>
                </div>
            </div>
        </body>
        </html>
        """
        
        imagens = [nome_grafico]
        
        sucesso, mensagem = self.notificador.enviar_email(assunto, corpo, imagens)
        return sucesso
    
    def atualizar_dashboard(self, planilha_id):
        """Atualiza um dashboard com dados atualizados"""
        planilha = self.sheets.abrir_planilha_por_key(planilha_id)
        if not planilha:
            return False
        
        # Lê os dados da aba de vendas
        dados_vendas = self.sheets.ler_aba(planilha, 'Vendas')
        if not dados_vendas:
            return False
        
        # Converte para DataFrame
        df_vendas = pd.DataFrame(dados_vendas)
        
        # Verifica se as colunas necessárias existem
        colunas_necessarias = ['Data', 'Produto', 'Quantidade', 'Valor Total']
        if not all(coluna in df_vendas.columns for coluna in colunas_necessarias):
            return False
        
        # Converte a coluna de data
        df_vendas['Data'] = pd.to_datetime(df_vendas['Data'], format='%d/%m/%Y')
        
        # Cria dados para o dashboard
        
        # 1. Vendas por mês
        df_vendas['Mês'] = df_vendas['Data'].dt.strftime('%m/%Y')
        vendas_por_mes = df_vendas.groupby('Mês')['Quantidade'].sum().reset_index()
        vendas_por_mes = vendas_por_mes.sort_values('Mês')
        
        # 2. Receita por mês
        receita_por_mes = df_vendas.groupby('Mês')['Valor Total'].sum().reset_index()
        receita_por_mes = receita_por_mes.sort_values('Mês')
        
        # 3. Top 5 produtos
        top_produtos = df_vendas.groupby('Produto')['Quantidade'].sum().reset_index()
        top_produtos = top_produtos.sort_values('Quantidade', ascending=False).head(5)
        
        # Cria a aba do dashboard
        aba_dashboard = self.sheets.adicionar_aba(planilha, 'Dashboard')
        if not aba_dashboard:
            return False
        
        # Prepara os dados para o dashboard
        dados_dashboard = [
            ["Dashboard de Vendas", "", "", "", ""],
            ["Atualizado em:", datetime.now().strftime("%d/%m/%Y %H:%M"), "", "", ""],
            ["", "", "", "", ""],
            ["Vendas por Mês", "", "", "", ""],
        ]
        
        # Adiciona dados de vendas por mês
        for _, row in vendas_por_mes.iterrows():
            dados_dashboard.append([row['Mês'], row['Quantidade'], "", "", ""])
        
        dados_dashboard.append(["", "", "", "", ""])
        dados_dashboard.append(["Receita por Mês", "", "", "", ""])
        
        # Adiciona dados de receita por mês
        for _, row in receita_por_mes.iterrows():
            dados_dashboard.append([row['Mês'], f"R$ {row['Valor Total']:.2f}", "", "", ""])
        
        dados_dashboard.append(["", "", "", "", ""])
        dados_dashboard.append(["Top 5 Produtos", "", "", "", ""])
        
        # Adiciona dados de top produtos
        for _, row in top_produtos.iterrows():
            dados_dashboard.append([row['Produto'], row['Quantidade'], "", "", ""])
        
        # Escreve os dados na aba do dashboard
        resultado = self.sheets.escrever_dados(planilha, 'Dashboard', dados_dashboard)
        
        return resultado


# Função para gerar dados de exemplo
def gerar_dados_vendas_exemplo(num_registros=100):
    """Gera dados de vendas de exemplo"""
    produtos = [
        "Notebook", "Smartphone", "Tablet", "Monitor", "Teclado", 
        "Mouse", "Headset", "Impressora", "Webcam", "HD Externo"
    ]
    
    precos = {
        "Notebook": 3500.00,
        "Smartphone": 2000.00,
        "Tablet": 1500.00,
        "Monitor": 800.00,
        "Teclado": 150.00,
        "Mouse": 80.00,
        "Headset": 200.00,
        "Impressora": 600.00,
        "Webcam": 250.00,
        "HD Externo": 400.00
    }
    
    # Data inicial (3 meses atrás)
    data_inicial = datetime.now() - timedelta(days=90)
    
    dados_vendas = []
    
    for _ in range(num_registros):
        # Gera uma data aleatória nos últimos 3 meses
        dias_aleatorios = np.random.randint(0, 90)
        data_venda = data_inicial + timedelta(days=dias_aleatorios)
        data_formatada = data_venda.strftime("%d/%m/%Y")
        
        # Seleciona um produto aleatório
        produto = np.random.choice(produtos)
        
        # Gera uma quantidade aleatória entre 1 e 5
        quantidade = np.random.randint(1, 6)
        
        # Obtém o preço do produto
        valor_unitario = precos[produto]
        
        # Adiciona uma pequena variação no preço (±10%)
        variacao = np.random.uniform(-0.1, 0.1)
        valor_unitario = valor_unitario * (1 + variacao)
        
        dados_vendas.append({
            'data': data_formatada,
            'produto': produto,
            'quantidade': quantidade,
            'valor_unitario': round(valor_unitario, 2)
        })
    
    return dados_vendas


def main():
    print("===== AUTOMAÇÃO DE PLANILHAS DO GOOGLE SHEETS =====\n")
    
    # Verifica se os arquivos necessários existem
    if not os.path.exists('credentials.json'):
        print("Arquivo de credenciais 'credentials.json' não encontrado.")
        print("Por favor, siga as instruções para criar suas credenciais:")
        print("1. Acesse https://console.cloud.google.com/")
        print("2. Crie um novo projeto")
        print("3. Ative a API do Google Sheets e Google Drive")
        print("4. Crie uma conta de serviço e baixe o arquivo JSON de credenciais")
        print("5. Renomeie o arquivo para 'credentials.json' e coloque-o na mesma pasta deste script")
        print("6. Compartilhe sua planilha com o e-mail da conta de serviço")
        return
    
    # Menu de opções
    print("Escolha uma opção:")
    print("1. Criar uma nova planilha de exemplo")
    print("2. Atualizar dados em uma planilha existente")
    print("3. Gerar relatório mensal")
    print("4. Atualizar dashboard")
    print("5. Sair")
    
    opcao = input("\nOpção: ")
    
    automacao = AutomacaoTarefas()
    
    if opcao == '1':
        print("\nEsta opção criaria uma nova planilha de exemplo.")
        print("No entanto, para criar uma planilha, você precisa ter configurado corretamente suas credenciais.")
        print("Além disso, você precisaria compartilhar a planilha com o e-mail da conta de serviço.")
        print("\nPara fins de demonstração, vamos gerar dados de exemplo localmente:")
        
        dados_vendas = gerar_dados_vendas_exemplo()
        
        print(f"\nGerados {len(dados_vendas)} registros de vendas de exemplo.")
        print("Primeiros 5 registros:")
        
        for i, venda in enumerate(dados_vendas[:5]):
            print(f"\nRegistro {i+1}:")
            print(f"  Data: {venda['data']}")
            print(f"  Produto: {venda['produto']}")
            print(f"  Quantidade: {venda['quantidade']}")
            print(f"  Valor Unitário: R$ {venda['valor_unitario']:.2f}")
            print(f"  Valor Total: R$ {venda['quantidade'] * venda['valor_unitario']:.2f}")
    
    elif opcao == '2':
        print("\nPara atualizar dados em uma planilha existente, você precisa fornecer o ID da planilha.")
        print("O ID da planilha pode ser encontrado na URL da planilha.")
        print("Exemplo: https://docs.google.com/spreadsheets/d/[ID_DA_PLANILHA]/edit")
        
        planilha_id = input("\nDigite o ID da planilha: ")
        
        if not planilha_id.strip():
            print("ID da planilha não fornecido. Operação cancelada.")
            return
        
        print("\nGerando dados de exemplo...")
        dados_vendas = gerar_dados_vendas_exemplo()
        
        print(f"\nAtualizando planilha com {len(dados_vendas)} registros...")
        resultado = automacao.atualizar_dados_vendas(planilha_id, dados_vendas)
        
        if resultado:
            print("\nDados atualizados com sucesso!")
        else:
            print("\nErro ao atualizar dados. Verifique o ID da planilha e suas credenciais.")
    
    elif opcao == '3':
        print("\nPara gerar um relatório mensal, você precisa fornecer o ID da planilha.")
        planilha_id = input("\nDigite o ID da planilha: ")
        
        if not planilha_id.strip():
            print("ID da planilha não fornecido. Operação cancelada.")
            return
        
        mes = int(input("\nDigite o mês (1-12): "))
        ano = int(input("Digite o ano: "))
        
        if mes < 1 or mes > 12:
            print("Mês inválido. Operação cancelada.")
            return
        
        print(f"\nGerando relatório para {mes:02d}/{ano}...")
        resultado = automacao.gerar_relatorio_mensal(planilha_id, mes, ano)
        
        if resultado:
            print("\nRelatório gerado com sucesso!")
        else:
            print("\nErro ao gerar relatório. Verifique o ID da planilha e suas credenciais.")
    
    elif opcao == '4':
        print("\nPara atualizar o dashboard, você precisa fornecer o ID da planilha.")
        planilha_id = input("\nDigite o ID da planilha: ")
        
        if not planilha_id.strip():
            print("ID da planilha não fornecido. Operação cancelada.")
            return
        
        print("\nAtualizando dashboard...")
        resultado = automacao.atualizar_dashboard(planilha_id)
        
        if resultado:
            print("\nDashboard atualizado com sucesso!")
        else:
            print("\nErro ao atualizar dashboard. Verifique o ID da planilha e suas credenciais.")
    
    elif opcao == '5':
        print("\nPrograma finalizado.")
        return
    
    else:
        print("\nOpção inválida.")


if __name__ == "__main__":
    main()