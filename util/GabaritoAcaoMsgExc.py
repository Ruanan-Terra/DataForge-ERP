import pandas as pd
import numpy as np
import glob
import os
import sys
import re
from datetime import datetime
user_profile_path = os.path.expanduser("~")



class GestaoAcaoMsgExc:
    def __init__(self):
        self.path_programadores = os.getenv("ERP_DATA_DIR", "./data") + "/Historicos/Dados Responsaveis"
        self.path_final_file = os.getenv("ERP_DATA_DIR", "./data") + "/Consolidados"
        self.hist_filename = "historico_consolidado_acoes.json"
        
        files_path = os.path.join(self.path_programadores, '*')
        self.files = sorted(glob.iglob(files_path), key=os.path.getctime, reverse=True)
        
    def _read_planejados(self):
        df_hist_total = []
        for _file in self.files[:5]:
            df_temp = pd.read_parquet(_file,
                                      columns=["Ordem", "Tipo de ordem", "Ação msg exc", "Evidência msg exc", "minDeadLine"])
            
            df_temp.replace(to_replace=["NaT", "NaN", "None"], value=np.nan, inplace=True)
            df_temp = df_temp[df_temp["minDeadLine"].notna()]

            # Extração de data robusta com expressão regular
            date_str = os.path.basename(_file)
            match = re.search(r'(\d{2}_\d{2}_\d{4})', date_str)
            extracted_date_str = match.group(1)
            df_temp["_file"] = pd.to_datetime(extracted_date_str, format='%d_%m_%Y', errors='coerce')
            
            df_hist_total.append(df_temp)
            
        if not df_hist_total:
            return pd.DataFrame()

        df_arquivos = pd.concat(df_hist_total, ignore_index=True)
        return df_arquivos[["Ordem", "_file", "Ação msg exc", "Evidência msg exc"]]

    def _read_hist(self):
        hist_path = os.path.join(self.path_final_file, self.hist_filename)
        try:
            df_hist = pd.read_json(hist_path)
            df_hist["_file"] = pd.to_datetime(df_hist["_file"])
            return df_hist
        except FileNotFoundError:
            sys.exit()

    def define_ordens(self):
        df_planejador = self._read_planejados()
        df_hist = self._read_hist()

        df_completo = pd.concat([df_hist, df_planejador], ignore_index=True)
        
        # Remove ordens sem data válida que podem ter sido criadas por erro
        df_completo.dropna(subset=['_file'], inplace=True)
        df_completo.dropna(subset=['Ação msg exc'], inplace=True)

        # Lógica simplificada: seleciona a linha inteira com a data máxima por Ordem
        df_final = df_completo.loc[df_completo.groupby("Ordem")["_file"].idxmax()]
        
        output_path = os.path.join(self.path_final_file, self.hist_filename)
        df_final.drop_duplicates(subset=["Ordem"], keep="last", inplace=True)
        df_final.to_json(output_path, orient='records', indent=4, date_format='iso')
        
        return df_final

if __name__ == "__main__":
    self = GestaoAcaoMsgExc()