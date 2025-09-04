# Automação de Tarefas do Dia a Dia

Este repositório contém scripts Python para automação de tarefas do dia a dia, desenvolvidos como parte de um portfólio para demonstrar habilidades em automação e desenvolvimento Python.

## Projetos Incluídos

### 1. Organizador Automático de Arquivos

**Arquivo:** `organizador_arquivos.py`

**Funcionalidades:**
- Organiza arquivos por tipo (documentos, imagens, vídeos, etc.)
- Monitora uma pasta em tempo real e organiza novos arquivos automaticamente
- Registra todas as operações em um arquivo de log

**Como usar:**
```bash
python organizador_arquivos.py
```

**Dependências:**
- watchdog

**Instalação das dependências:**
```bash
pip install watchdog
```

### 2. Enviador Automático de Relatórios

**Arquivo:** `enviador_relatorios.py`

**Funcionalidades:**
- Gera relatórios em formato PDF ou Excel com dados personalizáveis
- Cria gráficos e tabelas automaticamente
- Envia os relatórios por e-mail
- Pode ser agendado para execução diária

**Como usar:**
```bash
python enviador_relatorios.py
```

**Dependências:**
- pandas
- matplotlib
- fpdf

**Instalação das dependências:**
```bash
pip install pandas matplotlib fpdf
```

**Configuração:**
Antes de usar o enviador de relatórios, você precisa configurar o arquivo `email_config.ini` com suas informações de e-mail. Um arquivo de exemplo será criado na primeira execução.

### 3. Automação de Planilhas do Google Sheets

**Arquivo:** `automacao_google_sheets.py`

**Funcionalidades:**
- Leitura e escrita de dados em planilhas do Google Sheets
- Formatação automática de células
- Geração de gráficos e relatórios
- Envio de notificações baseadas em dados

**Como usar:**
```bash
python automacao_google_sheets.py
```

**Dependências:**
- pandas
- numpy
- matplotlib
- gspread
- oauth2client

**Instalação das dependências:**
```bash
pip install pandas numpy matplotlib gspread oauth2client
```

**Configuração:**
Para usar a automação do Google Sheets, você precisa:
1. Criar um projeto no Google Cloud Console
2. Ativar a API do Google Sheets e Google Drive
3. Criar uma conta de serviço e baixar o arquivo JSON de credenciais
4. Renomear o arquivo para `credentials.json` e colocá-lo na mesma pasta do script
5. Compartilhar sua planilha com o e-mail da conta de serviço

## Requisitos do Sistema

- Python 3.6 ou superior
- Bibliotecas listadas em cada projeto

## Instalação de Todas as Dependências

Para instalar todas as dependências necessárias para todos os projetos, execute:

```bash
pip install watchdog pandas matplotlib fpdf numpy gspread oauth2client
```

## Uso em Produção

Para uso em produção, considere:

1. Configurar os scripts para execução automática usando agendadores de tarefas:
   - Windows: Agendador de Tarefas
   - Linux/Mac: cron

2. Implementar tratamento de erros mais robusto

3. Configurar logs em um local centralizado

## Contribuições

Contribuições são bem-vindas! Sinta-se à vontade para abrir issues ou enviar pull requests com melhorias.

## Licença

Este projeto está licenciado sob a licença MIT - veja o arquivo LICENSE para detalhes.