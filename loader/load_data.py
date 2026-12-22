import pandas as pd
import numpy as np
from datetime import datetime
import os
from util import excel_util as util
user_profile_path = os.path.expanduser("~")

class LoadData:
    def __init__(self):
        # [Diretório Corporativo Genérico]
        ## [Diretório Local Genérico]
        self.path = os.getenv("ERP_DATA_DIR", "./data") + "/BasesSAP"# [Diretório de Rede Genérico]
        self.df = pd.DataFrame()
        
    def load_coois(self, arq = "COOIS.xlsx"): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq),
                                    dtype={"Ordem" : str,
                                           "Respon.ctrl.produção" : str,
                                           "Obra" : str,
                                           "Elemento PEP" : str,
                                           "Nº do material" : str,
                                           "Criado por" : str,
                                           "Prioridade" : str})
            self.df["Respon.ctrl.produção"] = self.df["Respon.ctrl.produção"].str.zfill(3)
           
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self
    
    def load_coois_comp(self, arq = "CooisCompPCO.xlsx"): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq),
                                    usecols=["Ordem", "Material", "Texto breve material"],
                                    dtype={"Ordem" : str,
                                           "Material" : str,
                                           "Texto breve material" : str})
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self
    
    def load_mara(self, arq = "MARA.xlsx"): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq), dtype = str)
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self
    util.fecha_excel()
    def load_exception_messages(self, arq = "ExceptionMessages.xlsx"): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq),
                                    dtype={"Mensagem de exceção" : str,
                                           "Mensagem de exceção.1" : str,
                                           "Mensagem de exceção.2" : str,
                                           "Mensagem de exceção.3" : str,
                                           "Respon.ctrl.produção" : str})
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self
    
    def load_quality_claims(self, arq = "QualityClaims.xlsx"): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq),
                                    dtype={"QCR" : str,
                                           "Obra" : str,
                                           "O.V." : str,
                                           "N. Pedido" : str})
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self
    
    def load_project_characteristics(self, arq = "ProjectCharacteristics.xlsx", dtype = str): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq))
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self
    
    def load_prps(self, arq = "prps_docs_esp.xlsx"): 
        try:
            self.df = pd.read_excel(os.path.join(self.path, arq))
        except FileNotFoundError:
            print("Arquivo não encontrado." + os.path.join(self.path, arq))
            return pd.DataFrame()
        except pd.errors.EmptyDataError:
            print("Arquivo vazio: não há dados para ler.")
            return pd.DataFrame()
        except UnicodeDecodeError:
            print("Erro de codificação: verifique o encoding do arquivo.")
            return pd.DataFrame()
        except PermissionError:
            print('Sem permissão para acessar o arquivo' + os.path.join(self.path, arq))
            return pd.DataFrame()
        except ImportError:
            print("Erro na importação do engine Excel. Verifique se as bibliotecas necessárias estão instaladas.")
            return pd.DataFrame()
        except Exception as e:
            print("Erro inesperado:", e)
            return pd.DataFrame()
        return self

if __name__ == "__main__":
    self = LoadData()
    # self.load_coois().df
    # self.load_mara().df
    # self.load_exception_messages().df
    # self.load_quality_claims().df
    # self.load_project_characteristics().df
    # self.load_prps().df

