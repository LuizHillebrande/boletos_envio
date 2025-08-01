# 📧 Sistema Automatizado de Envio de E-mails com Anexos PDF

Sistema completo para envio automatizado de e-mails com anexos PDF, utilizando interface gráfica moderna e inteligência artificial para matching de arquivos.

## 🚀 Funcionalidades

- **📊 Leitura de Excel**: Processa dados de empresas automaticamente por mês/ano
- **🏢 Agrupamento Inteligente**: Agrupa empresas por código empresarial
- **🔍 Fuzzy Matching**: Encontra PDFs usando correspondência aproximada
- **📧 E-mails HTML**: Design responsivo e profissional
- **🎨 Interface Moderna**: GUI com CustomTkinter e seleção de período
- **📈 Progresso em Tempo Real**: Acompanhamento do envio
- **📝 Logs Detalhados**: Registro completo de todas as operações
- **📅 Seleção de Período**: Interface para escolher mês/ano dos dados

## 📋 Requisitos

### Sistema
- Python 3.8+
- Windows 10/11 (testado)
- Conexão com internet

### Dependências
```
pandas==2.1.4
openpyxl==3.1.2
fuzzywuzzy==0.18.0
python-Levenshtein==0.23.0
customtkinter==5.2.0
Pillow==10.1.0
```

## 🛠️ Instalação

1. **Clone ou baixe o projeto**
2. **Instale as dependências**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Execute o sistema**:
   ```bash
   python main.py
   ```

## 📁 Estrutura do Projeto

```
Honorarios_email/
├── main.py                 # Arquivo principal
├── gui.py                  # Interface gráfica
├── excel_reader.py         # Leitura de Excel com sheets por mês/ano
├── pdf_finder.py           # Busca de PDFs
├── email_sender.py         # Envio de e-mails
├── config.py               # Configurações centralizadas
├── test_system.py          # Script de testes
├── requirements.txt        # Dependências
├── README.md              # Documentação completa
├── INSTRUCOES_RAPIDAS.md  # Guia rápido
└── Relacao_Email_Wpp.xlsx # Dados das empresas
```

## 📊 Formato do Excel

O arquivo Excel deve conter **sheets organizados por mês/ano**:

### Nomenclatura dos Sheets
- Formato: `MM-YY` (exemplo: `01-25`, `02-25`)
- Mês com 2 dígitos: `01`, `02`, `03`, ..., `12`
- Ano com 2 dígitos: `25`, `26`, `27`, etc.

### Estrutura das Colunas
| Coluna | Índice | Descrição |
|--------|--------|-----------|
| B | 1 | Nome da empresa |
| D | 3 | E-mail da empresa |
| E | 4 | Código do grupo empresarial |

### Regras de Agrupamento:
- **Célula vazia**: Empresa individual
- **Mesmo código**: Empresas do mesmo grupo
- **E-mail único**: Um e-mail por grupo

## 📎 Configuração de PDFs

### Localização
```
C:\Users\Logika\Desktop\Boletos_email
```

### Nomenclatura
- PDFs devem conter o nome da empresa no nome do arquivo
- Sistema usa fuzzy matching para correspondência aproximada
- Exemplo: `Empresa ABC Ltda.pdf` para empresa "Empresa ABC Ltda"

## 🎯 Como Usar

### 1. Configuração Inicial
1. Abra o sistema: `python main.py`
2. Preencha e-mail e senha do remetente
3. Clique em "Testar Conexão"

### 2. Seleção de Período
1. Selecione o **mês** desejado (1-12)
2. Selecione o **ano** desejado (2020-2030)
3. O sistema mostrará se o sheet está disponível

### 3. Configuração de Arquivos
1. Selecione o arquivo Excel (`Relacao_Email_Wpp.xlsx`)
2. Configure o diretório de PDFs
3. Clique em "Carregar Dados"

### 4. Revisão dos Dados
- Verifique as empresas carregadas
- Confirme os grupos empresariais
- Analise os PDFs encontrados

### 5. Envio de E-mails
1. Clique em "Enviar E-mails"
2. Confirme o envio
3. Acompanhe o progresso

## 📧 Formato dos E-mails

### E-mails Individuais
- Assunto: "Documentação - [Nome da Empresa]"
- Conteúdo HTML com design profissional
- Anexo: PDF correspondente

### E-mails de Grupo
- Assunto: "Documentação - Grupo Empresarial (X empresas)"
- Lista todas as empresas do grupo
- Anexos: PDFs de todas as empresas do grupo

## 🔧 Configurações Avançadas

### SMTP (Gmail)
- Servidor: `smtp.gmail.com`
- Porta: `587`
- Autenticação: TLS
- App Password necessário

### Fuzzy Matching
- Threshold padrão: 80%
- Algoritmo: Token Sort Ratio
- Busca exata primeiro, depois aproximada

### Sheets por Período
- Formato: `MM-YY`
- Validação automática de mês/ano
- Interface para seleção de período

## 📝 Logs

O sistema gera logs detalhados em:
```
logs/email_sender.log
```

### Informações Registradas:
- Leitura do Excel por período
- Busca de PDFs
- Envio de e-mails
- Erros e avisos

## ⚠️ Troubleshooting

### Problemas Comuns

1. **Erro de Conexão SMTP**
   - Verifique e-mail e senha
   - Use App Password do Gmail
   - Verifique conexão com internet

2. **Sheet não encontrado**
   - Verifique se o mês/ano estão corretos
   - Confirme se o sheet existe no Excel
   - Verifique o formato `MM-YY`

3. **PDFs não encontrados**
   - Verifique o diretório de PDFs
   - Confirme a nomenclatura dos arquivos
   - Ajuste o threshold do fuzzy matching

4. **Excel não carrega**
   - Verifique o formato do arquivo
   - Confirme as colunas corretas
   - Verifique permissões de arquivo

### Dicas de Performance

1. **Para muitos e-mails**:
   - Envie em lotes pequenos
   - Use delays entre envios
   - Monitore os logs

2. **Para muitos PDFs**:
   - Organize os arquivos por nome
   - Use nomenclatura consistente
   - Evite caracteres especiais

## 🤝 Contribuição

Para contribuir com o projeto:

1. Fork o repositório
2. Crie uma branch para sua feature
3. Commit suas mudanças
4. Push para a branch
5. Abra um Pull Request

## 📄 Licença

Este projeto é de uso interno para envio de documentação empresarial.

## 👨‍💻 Autor

Sistema de Documentação - 2024

---

**⚠️ Importante**: Sempre teste o sistema com poucos e-mails antes de usar em produção! 