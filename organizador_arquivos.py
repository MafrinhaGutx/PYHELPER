#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
Organizador Automático de Arquivos

Este script monitora uma pasta específica e organiza automaticamente os arquivos
em subpastas com base em suas extensões.

Funcionalidades:
- Organiza arquivos por tipo (documentos, imagens, vídeos, etc.)
- Registra todas as operações em um arquivo de log
- Pode ser configurado para executar automaticamente em intervalos regulares
"""

import os
import shutil
import time
import logging
from datetime import datetime
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# Configuração de logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    filename='organizador_log.txt',
    filemode='a'
)

# Mapeamento de extensões para pastas
EXTENSOES = {
    # Documentos
    '.pdf': 'Documentos',
    '.doc': 'Documentos',
    '.docx': 'Documentos',
    '.txt': 'Documentos',
    '.rtf': 'Documentos',
    '.odt': 'Documentos',
    '.xlsx': 'Planilhas',
    '.xls': 'Planilhas',
    '.csv': 'Planilhas',
    '.pptx': 'Apresentacoes',
    '.ppt': 'Apresentacoes',
    
    # Imagens
    '.jpg': 'Imagens',
    '.jpeg': 'Imagens',
    '.png': 'Imagens',
    '.gif': 'Imagens',
    '.bmp': 'Imagens',
    '.svg': 'Imagens',
    '.tiff': 'Imagens',
    
    # Áudio
    '.mp3': 'Audio',
    '.wav': 'Audio',
    '.flac': 'Audio',
    '.aac': 'Audio',
    '.ogg': 'Audio',
    
    # Vídeo
    '.mp4': 'Videos',
    '.avi': 'Videos',
    '.mkv': 'Videos',
    '.mov': 'Videos',
    '.wmv': 'Videos',
    
    # Compactados
    '.zip': 'Compactados',
    '.rar': 'Compactados',
    '.7z': 'Compactados',
    '.tar': 'Compactados',
    '.gz': 'Compactados',
    
    # Executáveis
    '.exe': 'Executaveis',
    '.msi': 'Executaveis',
    
    # Código
    '.py': 'Codigo',
    '.java': 'Codigo',
    '.js': 'Codigo',
    '.html': 'Codigo',
    '.css': 'Codigo',
    '.php': 'Codigo',
    '.c': 'Codigo',
    '.cpp': 'Codigo',
    '.h': 'Codigo',
    '.json': 'Codigo',
    '.xml': 'Codigo',
}


class OrganizadorArquivos:
    def __init__(self, pasta_origem):
        self.pasta_origem = pasta_origem
        # Verifica se a pasta de origem existe
        if not os.path.exists(self.pasta_origem):
            os.makedirs(self.pasta_origem)
            logging.info(f"Pasta de origem criada: {self.pasta_origem}")
    
    def criar_pastas_destino(self):
        """Cria as pastas de destino se não existirem"""
        pastas_criadas = set()
        for pasta in EXTENSOES.values():
            if pasta not in pastas_criadas:
                pasta_destino = os.path.join(self.pasta_origem, pasta)
                if not os.path.exists(pasta_destino):
                    os.makedirs(pasta_destino)
                    logging.info(f"Pasta criada: {pasta_destino}")
                pastas_criadas.add(pasta)
        
        # Pasta para outros tipos de arquivos
        pasta_outros = os.path.join(self.pasta_origem, "Outros")
        if not os.path.exists(pasta_outros):
            os.makedirs(pasta_outros)
            logging.info(f"Pasta criada: {pasta_outros}")
    
    def organizar_arquivo(self, caminho_arquivo):
        """Organiza um único arquivo"""
        # Ignora arquivos que são o próprio script ou o arquivo de log
        if caminho_arquivo.endswith('organizador_arquivos.py') or caminho_arquivo.endswith('organizador_log.txt'):
            return
        
        # Obtém o nome e a extensão do arquivo
        nome_arquivo = os.path.basename(caminho_arquivo)
        nome_base, extensao = os.path.splitext(nome_arquivo)
        extensao = extensao.lower()
        
        # Determina a pasta de destino
        if extensao in EXTENSOES:
            pasta_destino = os.path.join(self.pasta_origem, EXTENSOES[extensao])
        else:
            pasta_destino = os.path.join(self.pasta_origem, "Outros")
        
        # Caminho completo do arquivo de destino
        arquivo_destino = os.path.join(pasta_destino, nome_arquivo)
        
        # Se o arquivo já existe no destino, adiciona timestamp ao nome
        if os.path.exists(arquivo_destino):
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            nome_base = f"{nome_base}_{timestamp}"
            arquivo_destino = os.path.join(pasta_destino, f"{nome_base}{extensao}")
        
        try:
            # Move o arquivo para a pasta de destino
            shutil.move(caminho_arquivo, arquivo_destino)
            logging.info(f"Arquivo movido: {nome_arquivo} -> {pasta_destino}")
            print(f"Arquivo organizado: {nome_arquivo} -> {pasta_destino}")
        except Exception as e:
            logging.error(f"Erro ao mover {nome_arquivo}: {str(e)}")
            print(f"Erro ao organizar {nome_arquivo}: {str(e)}")
    
    def organizar_pasta(self):
        """Organiza todos os arquivos na pasta de origem"""
        self.criar_pastas_destino()
        
        # Lista todos os arquivos na pasta de origem
        for item in os.listdir(self.pasta_origem):
            caminho_item = os.path.join(self.pasta_origem, item)
            
            # Verifica se é um arquivo (não uma pasta)
            if os.path.isfile(caminho_item):
                self.organizar_arquivo(caminho_item)
        
        logging.info("Organização completa")
        print("Organização de arquivos concluída!")


class ManipuladorEventos(FileSystemEventHandler):
    def __init__(self, organizador):
        self.organizador = organizador
    
    def on_created(self, event):
        # Ignora eventos de diretórios
        if not event.is_directory:
            print(f"Novo arquivo detectado: {event.src_path}")
            # Pequena pausa para garantir que o arquivo foi completamente escrito
            time.sleep(1)
            self.organizador.organizar_arquivo(event.src_path)


def monitorar_pasta(pasta_origem):
    """Monitora a pasta em busca de novos arquivos"""
    organizador = OrganizadorArquivos(pasta_origem)
    organizador.criar_pastas_destino()
    
    # Configura o observador
    manipulador_eventos = ManipuladorEventos(organizador)
    observador = Observer()
    observador.schedule(manipulador_eventos, pasta_origem, recursive=False)
    observador.start()
    
    print(f"Monitorando a pasta: {pasta_origem}")
    print("Pressione Ctrl+C para interromper")
    
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observador.stop()
    
    observador.join()


def main():
    print("===== ORGANIZADOR AUTOMÁTICO DE ARQUIVOS =====\n")
    
    # Solicita a pasta a ser organizada
    pasta_padrao = os.path.expanduser("~/Downloads")
    pasta_origem = input(f"Digite o caminho da pasta a ser organizada [padrão: {pasta_padrao}]: ")
    
    # Usa a pasta padrão se nenhuma for especificada
    if not pasta_origem.strip():
        pasta_origem = pasta_padrao
    
    # Expande o caminho do usuário se necessário
    pasta_origem = os.path.expanduser(pasta_origem)
    
    # Verifica se a pasta existe
    if not os.path.exists(pasta_origem):
        criar = input(f"A pasta {pasta_origem} não existe. Deseja criá-la? (s/n): ")
        if criar.lower() == 's':
            os.makedirs(pasta_origem)
        else:
            print("Operação cancelada.")
            return
    
    # Pergunta se deseja organizar os arquivos existentes
    organizar_existentes = input("Deseja organizar os arquivos existentes na pasta? (s/n): ")
    if organizar_existentes.lower() == 's':
        organizador = OrganizadorArquivos(pasta_origem)
        organizador.organizar_pasta()
    
    # Pergunta se deseja monitorar a pasta
    monitorar = input("Deseja monitorar a pasta para organizar novos arquivos automaticamente? (s/n): ")
    if monitorar.lower() == 's':
        monitorar_pasta(pasta_origem)
    else:
        print("Programa finalizado.")


if __name__ == "__main__":
    main()