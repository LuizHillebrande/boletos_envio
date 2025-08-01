"""
Configurações do Sistema de Envio de E-mails

Este arquivo centraliza todas as configurações do sistema para facilitar
a manutenção e personalização.
"""

import os
from pathlib import Path

# Configurações de E-mail
EMAIL_CONFIG = {
    'smtp_server': 'smtp.gmail.com',
    'smtp_port': 587,
    'use_tls': True,
    'timeout': 30
}

# Configurações de Arquivos
FILE_CONFIG = {
    'excel_file': 'Relacao_Email_Wpp.xlsx',
    'pdf_directory': r'C:\Users\Logika\Desktop\Boletos_email',
    'log_directory': 'logs'
}

# Configurações de Fuzzy Matching
FUZZY_CONFIG = {
    'threshold': 80,  # Percentual mínimo de correspondência
    'scorer': 'token_sort_ratio',  # Algoritmo de matching
    'exact_match_first': True  # Buscar correspondência exata primeiro
}

# Configurações de Interface
GUI_CONFIG = {
    'window_title': 'Sistema de Envio de E-mails',
    'window_size': '800x700',
    'theme': 'dark',
    'color_theme': 'blue'
}

# Configurações de E-mail HTML
EMAIL_TEMPLATE_CONFIG = {
    'company_name': 'Sistema de Documentação',
    'email_signature': 'Equipe de Documentação',
    'footer_text': 'Este e-mail foi enviado automaticamente pelo sistema de documentação.',
    
    # Cores do template
    'primary_color': '#667eea',
    'secondary_color': '#764ba2',
    'background_color': '#f9f9f9',
    'text_color': '#333',
    'border_color': '#eee'
}

# Configurações de Logging
LOGGING_CONFIG = {
    'level': 'INFO',
    'format': '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    'file_encoding': 'utf-8',
    'max_file_size': 10 * 1024 * 1024,  # 10MB
    'backup_count': 5
}

# Configurações de Performance
PERFORMANCE_CONFIG = {
    'max_emails_per_batch': 10,
    'delay_between_emails': 2,  # segundos
    'max_retries': 3,
    'retry_delay': 5  # segundos
}

# Configurações de Validação
VALIDATION_CONFIG = {
    'min_company_name_length': 3,
    'email_pattern': r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$',
    'max_pdf_size': 10 * 1024 * 1024,  # 10MB
    'allowed_pdf_extensions': ['.pdf']
}

def get_project_root():
    """Retorna o diretório raiz do projeto"""
    return Path(__file__).parent

def get_log_directory():
    """Retorna o diretório de logs"""
    log_dir = get_project_root() / FILE_CONFIG['log_directory']
    log_dir.mkdir(exist_ok=True)
    return log_dir

def get_excel_path():
    """Retorna o caminho do arquivo Excel"""
    return get_project_root() / FILE_CONFIG['excel_file']

def get_pdf_directory():
    """Retorna o diretório de PDFs"""
    return Path(FILE_CONFIG['pdf_directory'])

def validate_config():
    """Valida as configurações do sistema"""
    errors = []
    
    # Verificar arquivo Excel
    excel_path = get_excel_path()
    if not excel_path.exists():
        errors.append(f"Arquivo Excel não encontrado: {excel_path}")
    
    # Verificar diretório de PDFs
    pdf_dir = get_pdf_directory()
    if not pdf_dir.exists():
        errors.append(f"Diretório de PDFs não encontrado: {pdf_dir}")
    
    # Verificar configurações de e-mail
    if not EMAIL_CONFIG['smtp_server']:
        errors.append("Servidor SMTP não configurado")
    
    if not (1 <= EMAIL_CONFIG['smtp_port'] <= 65535):
        errors.append("Porta SMTP inválida")
    
    # Verificar configurações de fuzzy matching
    if not (0 <= FUZZY_CONFIG['threshold'] <= 100):
        errors.append("Threshold de fuzzy matching deve estar entre 0 e 100")
    
    return errors

def print_config_summary():
    """Imprime um resumo das configurações"""
    print("📋 CONFIGURAÇÕES DO SISTEMA")
    print("=" * 40)
    
    print(f"📊 Arquivo Excel: {get_excel_path()}")
    print(f"📁 Diretório PDFs: {get_pdf_directory()}")
    print(f"📝 Diretório Logs: {get_log_directory()}")
    print(f"🔍 Threshold Fuzzy: {FUZZY_CONFIG['threshold']}%")
    print(f"📧 Servidor SMTP: {EMAIL_CONFIG['smtp_server']}:{EMAIL_CONFIG['smtp_port']}")
    print(f"⚡ Delay entre e-mails: {PERFORMANCE_CONFIG['delay_between_emails']}s")
    print(f"🔄 Tentativas máximas: {PERFORMANCE_CONFIG['max_retries']}")
    
    # Validar configurações
    errors = validate_config()
    if errors:
        print("\n⚠️  PROBLEMAS ENCONTRADOS:")
        for error in errors:
            print(f"   • {error}")
    else:
        print("\n✅ Todas as configurações estão válidas!")

if __name__ == "__main__":
    print_config_summary() 