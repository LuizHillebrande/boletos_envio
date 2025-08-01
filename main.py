#!/usr/bin/env python3
"""
Sistema Automatizado de Envio de E-mails com Anexos PDF

Este sistema permite:
- Leitura de dados de empresas de arquivo Excel
- Agrupamento automático por código empresarial
- Busca inteligente de PDFs usando fuzzy matching
- Envio de e-mails com anexos via interface gráfica
- Design HTML responsivo para os e-mails

Autor: Sistema de Documentação
Data: 2024
"""

import sys
import os
import logging
from pathlib import Path

# Adicionar diretório atual ao path para imports
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from gui import EmailSenderGUI

def setup_logging():
    """Configura sistema de logging"""
    log_dir = Path("logs")
    log_dir.mkdir(exist_ok=True)
    
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_dir / 'email_sender.log', encoding='utf-8'),
            logging.StreamHandler(sys.stdout)
        ]
    )

def check_dependencies():
    """Verifica se todas as dependências estão instaladas"""
    dependencies = [
        ('pandas', 'pandas'),
        ('openpyxl', 'openpyxl'), 
        ('fuzzywuzzy', 'fuzzywuzzy'),
        ('customtkinter', 'customtkinter'),
        ('Pillow', 'PIL')
    ]
    
    missing_packages = []
    
    for package_name, import_name in dependencies:
        try:
            __import__(import_name)
        except ImportError:
            missing_packages.append(package_name)
    
    if missing_packages:
        print("❌ Dependências faltando:")
        for package in missing_packages:
            print(f"   - {package}")
        print("\n📦 Instale as dependências com:")
        print("   pip install -r requirements.txt")
        return False
    
    print("✅ Todas as dependências estão instaladas")
    return True

def main():
    """Função principal"""
    print("🚀 Iniciando Sistema de Envio de E-mails")
    print("=" * 50)
    
    # Configurar logging
    setup_logging()
    logger = logging.getLogger(__name__)
    
    # Verificar dependências
    if not check_dependencies():
        logger.error("Dependências não atendidas")
        sys.exit(1)
    
    try:
        # Iniciar aplicação GUI
        logger.info("Iniciando interface gráfica")
        app = EmailSenderGUI()
        app.run()
        
    except KeyboardInterrupt:
        logger.info("Aplicação interrompida pelo usuário")
    except Exception as e:
        logger.error(f"Erro fatal na aplicação: {e}")
        print(f"❌ Erro: {e}")
        sys.exit(1)

if __name__ == "__main__":
    main() 