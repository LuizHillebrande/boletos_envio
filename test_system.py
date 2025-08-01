#!/usr/bin/env python3
"""
Script de teste para o Sistema de Envio de E-mails

Este script testa todas as funcionalidades principais do sistema:
- Leitura do Excel com sheets por mês/ano
- Busca de PDFs
- Criação de e-mails
- Interface gráfica
"""

import sys
import os
import logging
from pathlib import Path
from datetime import datetime

# Adicionar diretório atual ao path
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

def test_excel_reader():
    """Testa a leitura do arquivo Excel com sheets por mês/ano"""
    print("🧪 Testando leitura do Excel com sheets por mês/ano...")
    
    try:
        from excel_reader import ExcelReader
        
        # Verificar se o arquivo existe
        excel_file = "Relacao_Email_Wpp.xlsx"
        if not os.path.exists(excel_file):
            print(f"❌ Arquivo Excel não encontrado: {excel_file}")
            return False
        
        # Testar leitura
        reader = ExcelReader(excel_file)
        
        # Verificar sheets disponíveis
        available_sheets = reader.get_available_sheets()
        print(f"✅ Sheets disponíveis: {len(available_sheets)}")
        print(f"   📋 Sheets: {available_sheets[:5]}...")  # Mostra os primeiros 5
        
        # Testar com mês/ano atual
        current_month = datetime.now().month
        current_year = datetime.now().year
        
        # Testar validação de mês/ano
        print(f"   📅 Testando mês/ano atual: {current_month:02d}/{current_year}")
        
        # Verificar se existe sheet para o mês/ano atual
        sheet_info = reader.get_sheet_info(current_month, current_year)
        
        if sheet_info['available']:
            print(f"   ✅ Sheet {sheet_info['sheet_name']} encontrado ({sheet_info['total_rows']} linhas)")
            
            # Testar leitura de dados
            companies, groups = reader.get_all_companies(current_month, current_year)
            print(f"   📊 Empresas encontradas: {len(companies)}")
            print(f"   📁 Grupos criados: {len(groups)}")
            
            # Mostrar algumas empresas
            if companies:
                print("   📋 Primeiras empresas:")
                for i, company in enumerate(companies[:3]):
                    print(f"      {i+1}. {company['name']} - {company['email']}")
        else:
            print(f"   ⚠️  Sheet {sheet_info['sheet_name']} não encontrado")
            
            # Testar com um sheet que existe (se houver)
            if available_sheets:
                # Tentar com o primeiro sheet disponível
                first_sheet = available_sheets[0]
                print(f"   🔍 Testando com sheet disponível: {first_sheet}")
                
                # Tentar extrair mês/ano do nome do sheet
                try:
                    if '-' in first_sheet:
                        month_str, year_str = first_sheet.split('-')
                        test_month = int(month_str)
                        test_year = int(year_str)
                        
                        companies, groups = reader.get_all_companies(test_month, test_year)
                        print(f"   📊 Empresas encontradas: {len(companies)}")
                        print(f"   📁 Grupos criados: {len(groups)}")
                    else:
                        print(f"   ⚠️  Formato de sheet não reconhecido: {first_sheet}")
                except Exception as e:
                    print(f"   ❌ Erro ao testar sheet: {e}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erro ao testar Excel: {e}")
        return False

def test_pdf_finder():
    """Testa a busca de PDFs"""
    print("\n🔍 Testando busca de PDFs...")
    
    try:
        from pdf_finder import PDFFinder
        
        # Diretório de teste (pode não existir)
        pdf_dir = r"C:\Users\Logika\Desktop\Boletos_email"
        
        finder = PDFFinder(pdf_dir)
        
        if finder.validate_pdf_directory():
            print(f"✅ Diretório de PDFs válido!")
            print(f"   📄 PDFs encontrados: {len(finder.pdf_files)}")
            
            if finder.pdf_files:
                print("   📋 Primeiros PDFs:")
                for i, pdf in enumerate(finder.pdf_files[:5]):
                    pdf_name = os.path.basename(pdf)
                    print(f"      {i+1}. {pdf_name}")
        else:
            print("⚠️  Diretório de PDFs não encontrado (normal para teste)")
            print(f"   📁 Diretório esperado: {pdf_dir}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erro ao testar PDF Finder: {e}")
        return False

def test_email_sender():
    """Testa a criação de e-mails"""
    print("\n📧 Testando criação de e-mails...")
    
    try:
        from email_sender import EmailSender
        
        # Dados de teste
        test_companies = [
            {'name': 'Empresa Teste Ltda', 'email': 'teste@empresa.com', 'group_code': ''},
            {'name': 'Empresa Grupo A', 'email': 'grupo@empresa.com', 'group_code': 'GRUPO001'},
            {'name': 'Empresa Grupo B', 'email': 'grupo@empresa.com', 'group_code': 'GRUPO001'}
        ]
        
        # Testar criação de e-mail individual
        sender = EmailSender("teste@email.com", "senha")
        
        # Testar HTML individual
        html_individual = sender.create_html_email_content([test_companies[0]], 7, 2025, False)
        print("✅ E-mail individual criado com sucesso")
        
        # Testar HTML de grupo
        html_group = sender.create_html_email_content(test_companies[1:], 7, 2025, True)
        print("✅ E-mail de grupo criado com sucesso")
        
        # Testar assuntos
        subject_individual = sender.create_email_subject([test_companies[0]], 7, 2025, False)
        subject_group = sender.create_email_subject(test_companies[1:], 7, 2025, True)
        
        print(f"   📝 Assunto individual: {subject_individual}")
        print(f"   📝 Assunto grupo: {subject_group}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erro ao testar Email Sender: {e}")
        return False

def test_month_year_validation():
    """Testa a validação de mês/ano"""
    print("\n📅 Testando validação de mês/ano...")
    
    try:
        from excel_reader import ExcelReader
        
        # Testar com arquivo existente
        excel_file = "Relacao_Email_Wpp.xlsx"
        if os.path.exists(excel_file):
            reader = ExcelReader(excel_file)
            
            # Testar validações
            valid_tests = [
                (1, 2024, True),   # Válido
                (12, 2024, True),  # Válido
                (0, 2024, False),  # Mês inválido
                (13, 2024, False), # Mês inválido
                (6, 1999, False),  # Ano inválido
                (6, 2101, False),  # Ano inválido
            ]
            
            for month, year, expected in valid_tests:
                result = reader.validate_month_year(month, year)
                status = "✅" if result == expected else "❌"
                print(f"   {status} Mês {month:02d}, Ano {year}: {'Válido' if result else 'Inválido'}")
            
            # Testar busca de sheet
            current_month = datetime.now().month
            current_year = datetime.now().year
            
            sheet_name = reader.get_sheet_by_month_year(current_month, current_year)
            if sheet_name:
                print(f"   ✅ Sheet encontrado: {sheet_name}")
            else:
                print(f"   ⚠️  Sheet não encontrado para {current_month:02d}-{current_year}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erro ao testar validação mês/ano: {e}")
        return False

def test_dependencies():
    """Testa se todas as dependências estão instaladas"""
    print("📦 Testando dependências...")
    
    dependencies = [
        ('pandas', 'pandas'),
        ('openpyxl', 'openpyxl'), 
        ('fuzzywuzzy', 'fuzzywuzzy'),
        ('customtkinter', 'customtkinter'),
        ('Pillow', 'PIL')
    ]
    
    missing = []
    
    for dep_name, import_name in dependencies:
        try:
            __import__(import_name)
            print(f"   ✅ {dep_name}")
        except ImportError:
            print(f"   ❌ {dep_name}")
            missing.append(dep_name)
    
    if missing:
        print(f"\n❌ Dependências faltando: {', '.join(missing)}")
        print("   Execute: pip install -r requirements.txt")
        return False
    else:
        print("✅ Todas as dependências estão instaladas!")
        return True

def test_file_structure():
    """Testa a estrutura de arquivos do projeto"""
    print("\n📁 Testando estrutura de arquivos...")
    
    required_files = [
        'main.py',
        'gui.py', 
        'excel_reader.py',
        'pdf_finder.py',
        'email_sender.py',
        'requirements.txt',
        'README.md'
    ]
    
    missing_files = []
    
    for file in required_files:
        if os.path.exists(file):
            print(f"   ✅ {file}")
        else:
            print(f"   ❌ {file}")
            missing_files.append(file)
    
    if missing_files:
        print(f"\n❌ Arquivos faltando: {', '.join(missing_files)}")
        return False
    else:
        print("✅ Todos os arquivos estão presentes!")
        return True

def main():
    """Executa todos os testes"""
    print("🚀 Iniciando testes do Sistema de E-mails")
    print("=" * 50)
    
    # Configurar logging básico
    logging.basicConfig(level=logging.ERROR)
    
    tests = [
        ("Dependências", test_dependencies),
        ("Estrutura de Arquivos", test_file_structure),
        ("Validação Mês/Ano", test_month_year_validation),
        ("Leitura do Excel", test_excel_reader),
        ("Busca de PDFs", test_pdf_finder),
        ("Criação de E-mails", test_email_sender)
    ]
    
    passed = 0
    total = len(tests)
    
    for test_name, test_func in tests:
        print(f"\n{'='*20} {test_name} {'='*20}")
        if test_func():
            passed += 1
        print()
    
    print("=" * 50)
    print(f"📊 RESULTADO DOS TESTES")
    print(f"✅ Passou: {passed}/{total}")
    print(f"❌ Falhou: {total - passed}/{total}")
    
    if passed == total:
        print("\n🎉 Todos os testes passaram! O sistema está pronto para uso.")
        print("\n📝 Próximos passos:")
        print("   1. Configure seu e-mail e senha no sistema")
        print("   2. Selecione mês e ano desejados")
        print("   3. Ajuste o diretório de PDFs se necessário")
        print("   4. Execute: python main.py")
    else:
        print(f"\n⚠️  {total - passed} teste(s) falhou(aram). Verifique os erros acima.")
    
    return passed == total

if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1) 