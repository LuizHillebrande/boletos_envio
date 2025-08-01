#!/usr/bin/env python3
"""
Script para debugar a leitura do Excel
"""

import pandas as pd
import os

def debug_excel():
    """Debuga a leitura do Excel"""
    
    # Verificar se o arquivo existe
    excel_file = "Relacao_Email_Wpp.xlsx"
    print(f"📁 Verificando arquivo: {excel_file}")
    print(f"✅ Arquivo existe: {os.path.exists(excel_file)}")
    
    if not os.path.exists(excel_file):
        print("❌ Arquivo não encontrado!")
        return
    
    # Listar sheets disponíveis
    try:
        excel_data = pd.ExcelFile(excel_file)
        sheets = excel_data.sheet_names
        print(f"\n📋 Sheets disponíveis ({len(sheets)}):")
        for i, sheet in enumerate(sheets, 1):
            print(f"   {i}. {sheet}")
        
        # Testar sheet 07-25
        target_sheet = "07-25"
        print(f"\n🔍 Procurando sheet: {target_sheet}")
        
        if target_sheet in sheets:
            print(f"✅ Sheet {target_sheet} encontrado!")
            
            # Ler dados do sheet
            df = pd.read_excel(excel_file, sheet_name=target_sheet)
            print(f"📊 Total de linhas: {len(df)}")
            
            # Verificar linhas 7-35
            print(f"\n📋 Dados das linhas 7-35:")
            for i in range(6, 35):  # Índices 6-34 (linhas 7-35)
                if i < len(df):
                    row = df.iloc[i]
                    print(f"   Linha {i+1}:")
                    print(f"      Coluna B (1): '{row.iloc[1]}'")
                    print(f"      Coluna D (3): '{row.iloc[3]}'")
                    print(f"      Coluna E (4): '{row.iloc[4]}'")
                    print()
                else:
                    print(f"   Linha {i+1}: Fora do range (máximo: {len(df)})")
                    break
        else:
            print(f"❌ Sheet {target_sheet} não encontrado!")
            print(f"📋 Sheets disponíveis: {sheets}")
            
    except Exception as e:
        print(f"❌ Erro ao ler Excel: {e}")

if __name__ == "__main__":
    debug_excel() 