# 🚀 Instruções Rápidas - Sistema de E-mails

## ⚡ Início Rápido

### 1. Instalar Dependências
```bash
pip install -r requirements.txt
```

### 2. Executar Sistema
```bash
python main.py
```

### 3. Configuração Inicial
1. **E-mail e Senha**: Preencha seu e-mail Gmail e App Password
2. **Testar Conexão**: Clique em "Testar Conexão" para verificar
3. **Selecionar Período**: Escolha mês e ano dos dados
4. **Arquivos**: Confirme caminho do Excel e diretório de PDFs
5. **Carregar Dados**: Clique em "Carregar Dados"

### 4. Envio de E-mails
1. **Revisar Dados**: Verifique empresas e grupos na interface
2. **Confirmar Envio**: Clique em "Enviar E-mails"
3. **Acompanhar**: Monitore o progresso na barra

## 📋 Checklist Antes do Envio

- [ ] E-mail e senha configurados
- [ ] Conexão SMTP testada
- [ ] Mês e ano selecionados
- [ ] Sheet do período encontrado
- [ ] Arquivo Excel carregado
- [ ] PDFs encontrados
- [ ] Dados revisados
- [ ] Backup feito (opcional)

## 🔧 Configurações Importantes

### E-mail Gmail
- Use **App Password** (não senha normal)
- Ative autenticação de 2 fatores
- Gere App Password em: Google Account > Security > App Passwords

### Seleção de Período
- **Mês**: 1-12 (Janeiro = 1, Dezembro = 12)
- **Ano**: 2020-2030
- **Sheet**: Formato `MM-YY` (exemplo: `01-25` para Janeiro/2025)

### Diretório de PDFs
- Padrão: `C:\Users\Logika\Desktop\Boletos_email`
- PDFs devem conter nome da empresa
- Exemplo: `Empresa ABC Ltda.pdf`

### Excel
- Arquivo: `Relacao_Email_Wpp.xlsx`
- Sheets: Formato `MM-YY` (exemplo: `01-25`, `02-25`)
- Coluna B: Nome da empresa
- Coluna D: E-mail
- Coluna E: Código do grupo

## ⚠️ Dicas de Segurança

1. **Teste Primeiro**: Envie para poucos e-mails antes
2. **Verifique Período**: Confirme se o mês/ano estão corretos
3. **Verifique PDFs**: Confirme se todos os PDFs foram encontrados
4. **Monitore Logs**: Acompanhe o arquivo `logs/email_sender.log`
5. **Backup**: Faça backup dos dados antes do envio

## 🆘 Solução de Problemas

### Erro de Conexão SMTP
- Verifique e-mail e senha
- Use App Password do Gmail
- Verifique conexão com internet

### Sheet não encontrado
- Verifique se o mês/ano estão corretos
- Confirme se o sheet existe no Excel
- Verifique o formato `MM-YY` do sheet

### PDFs não encontrados
- Verifique diretório de PDFs
- Confirme nomenclatura dos arquivos
- Ajuste threshold do fuzzy matching

### Excel não carrega
- Verifique formato do arquivo
- Confirme colunas corretas
- Verifique permissões

## 📞 Suporte

Para problemas técnicos:
1. Verifique os logs em `logs/email_sender.log`
2. Execute `python test_system.py` para diagnóstico
3. Verifique configurações em `config.py`

## 📅 Formato dos Sheets

O Excel deve ter sheets organizados por mês/ano:

| Sheet | Período |
|-------|---------|
| `01-25` | Janeiro/2025 |
| `02-25` | Fevereiro/2025 |
| `03-25` | Março/2025 |
| ... | ... |
| `12-25` | Dezembro/2025 |

---

**⚠️ IMPORTANTE**: Sempre teste com poucos e-mails antes do envio em massa! 