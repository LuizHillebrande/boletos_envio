import os
import glob
from typing import List, Dict, Optional
from fuzzywuzzy import fuzz, process
import logging

class PDFFinder:
    def __init__(self, pdf_directory: str):
        self.pdf_directory = pdf_directory
        self.pdf_files = []
        self.logger = logging.getLogger(__name__)
        self._load_pdf_files()
    
    def _load_pdf_files(self):
        """Carrega lista de arquivos PDF disponíveis"""
        try:
            if os.path.exists(self.pdf_directory):
                pdf_pattern = os.path.join(self.pdf_directory, "*.pdf")
                self.pdf_files = glob.glob(pdf_pattern)
                self.logger.info(f"Encontrados {len(self.pdf_files)} arquivos PDF")
            else:
                self.logger.warning(f"Diretório de PDFs não encontrado: {self.pdf_directory}")
        except Exception as e:
            self.logger.error(f"Erro ao carregar PDFs: {e}")
    
    def get_pdf_filename(self, pdf_path: str) -> str:
        """Extrai nome do arquivo PDF sem extensão"""
        return os.path.splitext(os.path.basename(pdf_path))[0]
    
    def is_valid_pdf(self, pdf_path: str) -> bool:
        """Verifica se o PDF é válido (não é 'noname' ou vazio)"""
        if not pdf_path or not os.path.exists(pdf_path):
            return False
        
        filename = os.path.basename(pdf_path)
        filename_without_ext = os.path.splitext(filename)[0]
        
        # Verificar se o nome é válido
        invalid_names = ['noname', 'untitled', 'sem_nome', 'sem nome', '']
        if filename_without_ext.lower() in invalid_names:
            return False
        
        # Verificar se o arquivo tem tamanho mínimo (1KB)
        try:
            file_size = os.path.getsize(pdf_path)
            if file_size < 1024:  # Menos de 1KB
                return False
        except:
            return False
        
        return True
    
    def find_pdf_for_company(self, company_name: str, threshold: int = 80) -> Optional[str]:
        """Encontra PDF correspondente à empresa usando fuzzy matching"""
        if not self.pdf_files:
            self.logger.warning("Nenhum arquivo PDF disponível")
            return None
        
        # Lista de nomes de arquivos PDF
        pdf_names = [self.get_pdf_filename(pdf) for pdf in self.pdf_files]
        
        # Busca por correspondência exata primeiro
        for pdf_path in self.pdf_files:
            pdf_name = self.get_pdf_filename(pdf_path)
            if company_name.lower() in pdf_name.lower() or pdf_name.lower() in company_name.lower():
                if self.is_valid_pdf(pdf_path):
                    self.logger.info(f"Correspondência exata encontrada: {company_name} -> {pdf_name}")
                    return pdf_path
                else:
                    self.logger.warning(f"PDF inválido encontrado: {pdf_name}")
        
        # Busca por fuzzy matching
        try:
            best_match = process.extractOne(
                company_name, 
                pdf_names, 
                scorer=fuzz.token_sort_ratio,
                score_cutoff=threshold
            )
            
            if best_match:
                matched_name, score = best_match
                self.logger.info(f"Fuzzy match: {company_name} -> {matched_name} (score: {score})")
                
                # Encontra o caminho completo do arquivo
                for pdf_path in self.pdf_files:
                    if self.get_pdf_filename(pdf_path) == matched_name:
                        if self.is_valid_pdf(pdf_path):
                            return pdf_path
                        else:
                            self.logger.warning(f"PDF inválido encontrado via fuzzy match: {matched_name}")
                            return None
        except Exception as e:
            self.logger.error(f"Erro no fuzzy matching: {e}")
        
        self.logger.warning(f"PDF não encontrado para empresa: {company_name}")
        return None
    
    def find_pdfs_for_group(self, companies: List[Dict], threshold: int = 80) -> List[str]:
        """Encontra PDFs para todas as empresas de um grupo"""
        pdfs = []
        
        for company in companies:
            pdf_path = self.find_pdf_for_company(company['name'], threshold)
            if pdf_path and self.is_valid_pdf(pdf_path):
                pdfs.append(pdf_path)
            else:
                self.logger.warning(f"PDF não encontrado ou inválido para: {company['name']}")
        
        return pdfs
    
    def get_available_pdfs(self) -> List[str]:
        """Retorna lista de PDFs disponíveis"""
        return [self.get_pdf_filename(pdf) for pdf in self.pdf_files]
    
    def validate_pdf_directory(self) -> bool:
        """Valida se o diretório de PDFs existe e tem arquivos"""
        if not os.path.exists(self.pdf_directory):
            self.logger.error(f"Diretório não existe: {self.pdf_directory}")
            return False
        
        if not self.pdf_files:
            self.logger.warning(f"Nenhum PDF encontrado em: {self.pdf_directory}")
            return False
        
        return True 