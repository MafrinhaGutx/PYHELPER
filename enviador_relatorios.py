#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Enviador Automático de Relatórios

Este script gera relatórios em formato PDF ou Excel e os envia automaticamente por e-mail.
Pode ser configurado para executar diariamente através do agendador de tarefas do sistema.

Funcionalidades:
- Gera relatórios em PDF ou Excel com dados personalizáveis
- Envia os relatórios por e-mail automaticamente
- Pode ser agendado para execução diária
- Mantém um registro de relatórios enviados
"""

import os
import sys
import smtplib
import logging
import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime, timedelta
from email import encoders
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from fpdf import FPDF
import configparser
import random

# Configuração de logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    filename='relatorios_log.txt',
    filemode='a'
)

# Classe para gerar relatórios em PDF
class GeradorRelatorioPDF:
    def __init__(self, titulo, autor):
        self.pdf = FPDF()
        self.pdf.add_page()
        self.pdf.set_font("Arial", size=12)
        self.titulo = titulo
        self.autor = autor
        self.data = datetime.now().strftime("%d/%m/%Y")
        
        # Adiciona cabeçalho
        self.pdf.set_font("Arial", 'B', 16)
        self.pdf.cell(0, 10, self.titulo, 0, 1, 'C')
        self.pdf.set_font("Arial", size=10)
        self.pdf.cell(0, 10, f"Autor: {self.autor}", 0, 1)
        self.pdf.cell(0, 10, f"Data: {self.data}", 0, 1)
        self.pdf.ln(10)
        self.pdf.set_font("Arial", size=12)
    
    def adicionar_paragrafo(self, texto):
        """Adiciona um parágrafo ao relatório"""
        self.pdf.multi_cell(0, 10, texto)
        self.pdf.ln(5)
    
    def adicionar_titulo(self, texto):
        """Adiciona um título de seção ao relatório"""
        self.pdf.set_font("Arial", 'B', 14)
        self.pdf.cell(0, 10, texto, 0, 1)
        self.pdf.set_font("Arial", size=12)
    
    def adicionar_tabela(self, dados, cabecalho=None):
        """Adiciona uma tabela ao relatório"""
        # Configurações da tabela
        col_width = self.pdf.w / len(dados[0]) - 10
        row_height = 10
        
        # Adiciona cabeçalho se fornecido
        if cabecalho:
            self.pdf.set_font("Arial", 'B', 12)
            for item in cabecalho:
                self.pdf.cell(col_width, row_height, str(item), 1, 0, 'C')
            self.pdf.ln(row_height)
        
        # Adiciona dados
        self.pdf.set_font("Arial", size=12)
        for row in dados:
            for item in row:
                self.pdf.cell(col_width, row_height, str(item), 1, 0, 'C')
            self.pdf.ln(row_height)
        
        self.pdf.ln(5)
    
    def adicionar_grafico(self, nome_arquivo):
        """Adiciona um gráfico ao relatório"""
        if os.path.exists(nome_arquivo):
            self.pdf.image(nome_arquivo, x=10, w=self.pdf.w - 20)
            self.pdf.ln(5)
    
    def salvar(self, nome_arquivo):
        """Salva o relatório em um arquivo PDF"""
        self.pdf.output(nome_arquivo)
        return nome_arquivo


# Classe para gerar relatórios em Excel
class GeradorRelatorioExcel:
    def __init__(self, titulo):
        self.titulo = titulo
        self.data = datetime.now().strftime("%d/%m/%Y")
        self.planilhas = {}
    
    def adicionar_planilha(self, nome, dados, cabecalho=None):
        """Adiciona uma planilha ao relatório"""
        df = pd.DataFrame(dados)
        if cabecalho:
            df.columns = cabecalho
        self.planilhas[nome] = df
    
    def salvar(self, nome_arquivo):
        """Salva o relatório em um arquivo Excel"""
        with pd.ExcelWriter(nome_arquivo, engine='xlsxwriter') as writer:
            # Adiciona planilha de informações
            info_df = pd.DataFrame({
                'Informação': ['Título', 'Data de Geração'],
                'Valor': [self.titulo, self.data]
            })
            info_df.to_excel(writer, sheet_name='Informações', index=False)
            
            # Adiciona as planilhas de dados
            for nome, df in self.planilhas.items():
                df.to_excel(writer, sheet_name=nome, index=False)
                
                # Formata a planilha
                worksheet = writer.sheets[nome]
                workbook = writer.book
                
                # Formato para cabeçalho
                header_format = workbook.add_format({
                    'bold': True,
                    'text_wrap': True,
                    'valign': 'top',
                    'fg_color': '#D7E4BC',
                    'border': 1
                })
                
                # Aplica formato ao cabeçalho
                for col_num, value in enumerate(df.columns.values):
                    worksheet.write(0, col_num, value, header_format)
                
                # Ajusta largura das colunas
                for i, col in enumerate(df.columns):
                    column_width = max(df[col].astype(str).map(len).max(), len(col)) + 2
                    worksheet.set_column(i, i, column_width)
        
        return nome_arquivo


# Classe para enviar e-mails
class EnviadorEmail:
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
            sys.exit(1)
    
    def enviar(self, assunto, corpo, anexos=None):
        """Envia um e-mail com anexos"""
        # Configurações do servidor SMTP
        servidor = self.config['SMTP']['servidor']
        porta = int(self.config['SMTP']['porta'])
        email = self.config['SMTP']['email']
        senha = self.config['SMTP']['senha']
        usar_tls = self.config['SMTP'].getboolean('usar_tls')
        
        # Lista de destinatários
        destinatarios = [email.strip() for email in self.config['Destinatarios']['emails'].split(',')]
        
        # Cria a mensagem
        mensagem = MIMEMultipart()
        mensagem['From'] = email
        mensagem['To'] = ", ".join(destinatarios)
        mensagem['Subject'] = assunto
        
        # Adiciona o corpo da mensagem
        mensagem.attach(MIMEText(corpo, 'plain'))
        
        # Adiciona anexos
        if anexos:
            for anexo in anexos:
                if os.path.exists(anexo):
                    with open(anexo, 'rb') as arquivo:
                        parte = MIMEBase('application', 'octet-stream')
                        parte.set_payload(arquivo.read())
                    
                    # Codifica o arquivo para envio
                    encoders.encode_base64(parte)
                    
                    # Adiciona cabeçalho com nome do arquivo
                    nome_arquivo = os.path.basename(anexo)
                    parte.add_header(
                        'Content-Disposition',
                        f'attachment; filename= {nome_arquivo}',
                    )
                    
                    mensagem.attach(parte)
        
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


# Função para gerar dados de exemplo para o relatório
def gerar_dados_exemplo():
    """Gera dados de exemplo para o relatório"""
    # Dados de vendas por produto
    produtos = ['Produto A', 'Produto B', 'Produto C', 'Produto D', 'Produto E']
    vendas = [random.randint(100, 1000) for _ in range(len(produtos))]
    receita = [venda * random.uniform(10.0, 100.0) for venda in vendas]
    receita = [round(valor, 2) for valor in receita]
    
    dados_vendas = list(zip(produtos, vendas, receita))
    cabecalho_vendas = ['Produto', 'Unidades Vendidas', 'Receita (R$)']
    
    # Dados de vendas por região
    regioes = ['Norte', 'Nordeste', 'Centro-Oeste', 'Sudeste', 'Sul']
    vendas_regiao = [random.randint(500, 5000) for _ in range(len(regioes))]
    
    # Gera um gráfico de barras para vendas por região
    plt.figure(figsize=(10, 6))
    plt.bar(regioes, vendas_regiao, color='skyblue')
    plt.title('Vendas por Região')
    plt.xlabel('Região')
    plt.ylabel('Unidades Vendidas')
    plt.tight_layout()
    plt.savefig('vendas_por_regiao.png')
    plt.close()
    
    # Dados de vendas dos últimos 7 dias
    datas = [(datetime.now() - timedelta(days=i)).strftime("%d/%m/%Y") for i in range(7, 0, -1)]
    vendas_diarias = [random.randint(50, 500) for _ in range(len(datas))]
    
    dados_diarios = list(zip(datas, vendas_diarias))
    cabecalho_diarios = ['Data', 'Vendas']
    
    return {
        'vendas_produtos': (dados_vendas, cabecalho_vendas),
        'vendas_diarias': (dados_diarios, cabecalho_diarios),
        'grafico': 'vendas_por_regiao.png'
    }


def gerar_relatorio_pdf():
    """Gera um relatório em PDF com dados de exemplo"""
    # Gera dados de exemplo
    dados = gerar_dados_exemplo()
    
    # Cria o relatório PDF
    relatorio = GeradorRelatorioPDF("Relatório Diário de Vendas", "Sistema Automático")
    
    # Adiciona conteúdo ao relatório
    relatorio.adicionar_paragrafo("Este relatório apresenta um resumo das vendas realizadas no dia anterior. "
                                 "Os dados estão organizados por produto e por região, permitindo uma "
                                 "análise detalhada do desempenho de vendas.")
    
    # Adiciona seção de vendas por produto
    relatorio.adicionar_titulo("Vendas por Produto")
    relatorio.adicionar_paragrafo("A tabela abaixo apresenta as vendas e receita por produto:")
    relatorio.adicionar_tabela(dados['vendas_produtos'][0], dados['vendas_produtos'][1])
    
    # Adiciona gráfico de vendas por região
    relatorio.adicionar_titulo("Vendas por Região")
    relatorio.adicionar_paragrafo("O gráfico abaixo apresenta as vendas por região:")
    relatorio.adicionar_grafico(dados['grafico'])
    
    # Adiciona seção de vendas diárias
    relatorio.adicionar_titulo("Histórico de Vendas (Últimos 7 dias)")
    relatorio.adicionar_paragrafo("A tabela abaixo apresenta o histórico de vendas dos últimos 7 dias:")
    relatorio.adicionar_tabela(dados['vendas_diarias'][0], dados['vendas_diarias'][1])
    
    # Adiciona conclusão
    relatorio.adicionar_titulo("Conclusão")
    relatorio.adicionar_paragrafo("Com base nos dados apresentados, observa-se que o desempenho de vendas "
                                 "está dentro do esperado. Recomenda-se continuar monitorando os produtos "
                                 "com menor desempenho e investir em estratégias para aumentar as vendas "
                                 "nas regiões com menor participação.")
    
    # Salva o relatório
    data_atual = datetime.now().strftime("%Y%m%d")
    nome_arquivo = f"Relatorio_Vendas_{data_atual}.pdf"
    caminho_relatorio = relatorio.salvar(nome_arquivo)
    
    return caminho_relatorio


def gerar_relatorio_excel():
    """Gera um relatório em Excel com dados de exemplo"""
    # Gera dados de exemplo
    dados = gerar_dados_exemplo()
    
    # Cria o relatório Excel
    relatorio = GeradorRelatorioExcel("Relatório Diário de Vendas")
    
    # Adiciona planilha de vendas por produto
    relatorio.adicionar_planilha(
        "Vendas por Produto",
        dados['vendas_produtos'][0],
        dados['vendas_produtos'][1]
    )
    
    # Adiciona planilha de vendas diárias
    relatorio.adicionar_planilha(
        "Vendas Diárias",
        dados['vendas_diarias'][0],
        dados['vendas_diarias'][1]
    )
    
    # Adiciona planilha de análise
    analise = [
        ["Produto com maior venda", dados['vendas_produtos'][0][vendas.index(max(vendas))][0]],
        ["Produto com maior receita", dados['vendas_produtos'][0][receita.index(max(receita))][0]],
        ["Total de unidades vendidas", sum(vendas)],
        ["Receita total (R$)", round(sum(receita), 2)],
        ["Média diária de vendas", round(sum(vendas_diarias) / len(vendas_diarias), 2)]
    ]
    
    relatorio.adicionar_planilha(
        "Análise",
        analise,
        ["Métrica", "Valor"]
    )
    
    # Salva o relatório
    data_atual = datetime.now().strftime("%Y%m%d")
    nome_arquivo = f"Relatorio_Vendas_{data_atual}.xlsx"
    caminho_relatorio = relatorio.salvar(nome_arquivo)
    
    return caminho_relatorio


def main():
    print("===== ENVIADOR AUTOMÁTICO DE RELATÓRIOS =====\n")
    
    # Verifica se o arquivo de configuração existe
    if not os.path.exists('email_config.ini'):
        enviador = EnviadorEmail()  # Isso criará o arquivo de configuração padrão
        return
    
    # Pergunta qual tipo de relatório gerar
    print("Qual tipo de relatório deseja gerar?")
    print("1. PDF")
    print("2. Excel")
    print("3. Ambos")
    
    opcao = input("Escolha uma opção (1-3): ")
    
    anexos = []
    
    if opcao in ['1', '3']:
        print("\nGerando relatório PDF...")
        relatorio_pdf = gerar_relatorio_pdf()
        print(f"Relatório PDF gerado: {relatorio_pdf}")
        anexos.append(relatorio_pdf)
    
    if opcao in ['2', '3']:
        print("\nGerando relatório Excel...")
        relatorio_excel = gerar_relatorio_excel()
        print(f"Relatório Excel gerado: {relatorio_excel}")
        anexos.append(relatorio_excel)
    
    # Pergunta se deseja enviar o relatório por e-mail
    enviar = input("\nDeseja enviar o(s) relatório(s) por e-mail? (s/n): ")
    
    if enviar.lower() == 's':
        enviador = EnviadorEmail()
        
        data_atual = datetime.now().strftime("%d/%m/%Y")
        assunto = f"Relatório Diário de Vendas - {data_atual}"
        corpo = f"""Prezado(a),

Segue em anexo o relatório diário de vendas gerado em {data_atual}.

Este é um e-mail automático, por favor não responda.

Atenciosamente,
Sistema Automático de Relatórios"""
        
        print("\nEnviando e-mail...")
        sucesso, mensagem = enviador.enviar(assunto, corpo, anexos)
        print(mensagem)
    
    print("\nPrograma finalizado.")


# Variáveis globais para os dados de exemplo
produtos = ['Produto A', 'Produto B', 'Produto C', 'Produto D', 'Produto E']
vendas = [random.randint(100, 1000) for _ in range(len(produtos))]
receita = [venda * random.uniform(10.0, 100.0) for venda in vendas]
receita = [round(valor, 2) for valor in receita]
regioes = ['Norte', 'Nordeste', 'Centro-Oeste', 'Sudeste', 'Sul']
vendas_regiao = [random.randint(500, 5000) for _ in range(len(regioes))]
datas = [(datetime.now() - timedelta(days=i)).strftime("%d/%m/%Y") for i in range(7, 0, -1)]
vendas_diarias = [random.randint(50, 500) for _ in range(len(datas))]


if __name__ == "__main__":
    main()