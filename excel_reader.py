import pandas as pd
from typing import Dict, List, Tuple, Optional
import logging
import re

class ExcelReader:
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.data = None
        self.logger = logging.getLogger(__name__)
        self.available_sheets = []
        self._load_available_sheets()
    
    def _load_available_sheets(self):
        """Carrega lista de sheets disponíveis no Excel"""
        try:
            excel_file = pd.ExcelFile(self.file_path)
            self.available_sheets = excel_file.sheet_names
            self.logger.info(f"Sheets disponíveis: {self.available_sheets}")
        except Exception as e:
            self.logger.error(f"Erro ao carregar sheets: {e}")
            self.available_sheets = []
    
    def get_available_sheets(self) -> List[str]:
        """Retorna lista de sheets disponíveis"""
        return self.available_sheets
    
    def get_sheet_by_month_year(self, month: int, year: int) -> Optional[str]:
        """Encontra sheet correspondente ao mês/ano"""
        # Tentar formato MM-YY primeiro
        target_sheet_short = f"{month:02d}-{str(year)[-2:]}"
        # Tentar formato MM-YYYY depois
        target_sheet_full = f"{month:02d}-{year}"
        
        for sheet in self.available_sheets:
            if sheet == target_sheet_short or sheet == target_sheet_full:
                return sheet
        
        self.logger.warning(f"Sheet {target_sheet_short} ou {target_sheet_full} não encontrado")
        return None
    
    def validate_month_year(self, month: int, year: int) -> bool:
        """Valida se mês/ano são válidos"""
        if not (1 <= month <= 12):
            self.logger.error(f"Mês inválido: {month}")
            return False
        
        if not (2000 <= year <= 2100):
            self.logger.error(f"Ano inválido: {year}")
            return False
        
        return True
    
    def read_excel(self, month: int, year: int) -> bool:
        """Lê o arquivo Excel do sheet específico e retorna True se bem-sucedido"""
        try:
            # Validar mês/ano
            if not self.validate_month_year(month, year):
                return False
            
            # Encontrar sheet correspondente
            sheet_name = self.get_sheet_by_month_year(month, year)
            if not sheet_name:
                self.logger.error(f"Sheet para {month:02d}/{year} não encontrado")
                return False
            
            # Ler dados do sheet
            self.data = pd.read_excel(self.file_path, sheet_name=sheet_name)
            self.logger.info(f"Sheet {sheet_name} lido com sucesso: {len(self.data)} linhas")
            return True
            
        except Exception as e:
            self.logger.error(f"Erro ao ler arquivo Excel: {e}")
            return False
    
    def get_company_data(self) -> List[Dict]:
        """Extrai dados das empresas do Excel (apenas linhas 7 a 35)"""
        if self.data is None:
            return []
        
        companies = []
        
        # Iterar apenas das linhas 7 a 33 (índices 6 a 32 em Python)
        start_row = 5  # Linha 7 (índice 6)
        end_row = 32  # Linha 33 (índice 32)
        
        for index in range(start_row, end_row):
            if index >= len(self.data):
                break
                
            row = self.data.iloc[index]
            
            # Coluna B (index 1): nome da empresa
            # Coluna D (index 3): e-mail da empresa  
            # Coluna E (index 4): código do grupo empresarial
            company_name = str(row.iloc[1]) if pd.notna(row.iloc[1]) else ""
            email = str(row.iloc[3]) if pd.notna(row.iloc[3]) else ""
            group_code = str(row.iloc[4]) if pd.notna(row.iloc[4]) else ""
            
            if company_name and email and company_name != "nan":
                companies.append({
                    'name': company_name.strip(),
                    'email': email.strip(),
                    'group_code': group_code.strip() if group_code != "nan" else "",
                    'row_index': index + 1  # +1 para mostrar linha real do Excel
                })
        
        self.logger.info(f"Extraídas {len(companies)} empresas válidas das linhas 7-35")
        return companies
    
    def group_companies(self, companies: List[Dict]) -> Dict[str, List[Dict]]:
        """Agrupa empresas por código de grupo"""
        groups = {}
        
        for company in companies:
            group_code = company['group_code']
            
            if not group_code:  # Empresa individual
                # Usa o nome da empresa como chave única
                key = f"individual_{company['name']}"
                if key not in groups:
                    groups[key] = []
                groups[key].append(company)
            else:  # Empresa em grupo
                if group_code not in groups:
                    groups[group_code] = []
                groups[group_code].append(company)
        
        self.logger.info(f"Empresas agrupadas em {len(groups)} grupos")
        return groups
    
    def get_all_companies(self, month: int, year: int) -> Tuple[List[Dict], Dict[str, List[Dict]]]:
        """Retorna dados das empresas e grupos para o mês/ano especificado"""
        if not self.read_excel(month, year):
            return [], {}
        
        companies = self.get_company_data()
        groups = self.group_companies(companies)
        
        return companies, groups
    
    def get_sheet_info(self, month: int, year: int) -> Dict:
        """Retorna informações sobre o sheet do mês/ano"""
        sheet_name = self.get_sheet_by_month_year(month, year)
        
        if sheet_name:
            try:
                # Ler dados para contar linhas
                data = pd.read_excel(self.file_path, sheet_name=sheet_name)
                return {
                    'sheet_name': sheet_name,
                    'total_rows': len(data),
                    'available': True
                }
            except Exception as e:
                self.logger.error(f"Erro ao ler informações do sheet {sheet_name}: {e}")
                return {
                    'sheet_name': sheet_name,
                    'total_rows': 0,
                    'available': False,
                    'error': str(e)
                }
        else:
            # Mostrar ambos os formatos tentados
            target_sheet_short = f"{month:02d}-{str(year)[-2:]}"
            target_sheet_full = f"{month:02d}-{year}"
            return {
                'sheet_name': f"{target_sheet_short} ou {target_sheet_full}",
                'total_rows': 0,
                'available': False,
                'error': 'Sheet não encontrado'
            } 