import pandas as pd
import numpy as np
from datetime import datetime
import os
from pathlib import Path

class Valid:
    def __init__(self):
        self.path_mestre_ordem = Path(r"./data\BasesFinaisConsulta")
        self._columns = ['Planejador', 'Ordem', 'Obra', 'Kit/Planej. MRP', 'Motivo Macro ord atraso', 'Motivo Micro ord atraso', 'Prazo', 'Data Entrada Ordem', 'Data Entrada Msg Exc',
                         'Msg 07', 'Msg 10', 'Msg 15', 'Msg 20', 'minDeadLine', 'Ação msg exc', 'Evidência msg exc', 'Fonte', 'Data Tratamento', 'Status']
 
    def load_data(self):
        self.list_dfs = []
        for file_ in list(self.path_mestre_ordem.glob('*.xlsx')):
            if "MestreOrdens_" in str(file_):
                date_file = str(file_)[-15:-5].replace('_', '/')
                df_temp = pd.read_excel(file_, usecols = self._columns, engine="calamine", dtype = {"Ordem" : str})
                df_temp["File Date"] = date_file
                self.list_dfs.append(df_temp)
                print(f"Leitura - {str(file_)[-28:-16]} - {date_file}")
                
        self.df_final_ = pd.concat(self.list_dfs, ignore_index=True)
        self.df_final_["File Date"] = pd.to_datetime(self.df_final_["File Date"], format = "%d/%m/%Y")
        self.df_final_.sort_values(by = "File Date", ascending = True, inplace = True)
        
        self.lista_ordens = self.df_final_[(self.df_final_["File Date"] == datetime(day=7, month=11, year=2025)) & (self.df_final_["Status"] == "Atraso")]["Ordem"]

    def trataments_stack(self):
        self.df_final = self.df_final_.copy()

        df_melted = self.df_final.melt(
            id_vars=['Planejador', 'Ordem', 'File Date'], # Colunas que não mudam por enquanto
            value_vars=['Motivo Macro ord atraso', 'Motivo Micro ord atraso', 'Ação msg exc', 'Evidência msg exc'], # Colunas que vão virar 'Tipo'
            var_name='Tipo',     # Nome da nova coluna que conterá os cabeçalhos antigos
            value_name='Resposta' # Nome da coluna com os valores
        )
        df_melted["File Date"] = df_melted["File Date"].dt.strftime("%d/%m/%Y")

        df_resultado = df_melted.pivot_table(
            index=['Planejador', 'Ordem', 'Tipo'], # O que fixa as linhas
            columns='File Date',                   # O que vira as novas colunas
            values='Resposta',                     # Os valores que preenchem as células
            aggfunc='first'                        # Garante pegar o primeiro valor caso haja duplicatas
        )

        meu_index_datetime = pd.to_datetime(df_resultado.columns, dayfirst=True)
        index_ordenado = meu_index_datetime.sort_values()
        index_ordenado_texto = index_ordenado.strftime('%d/%m/%Y')
        
        df_resultado = df_resultado[index_ordenado_texto]

        df_resultado = df_resultado.reset_index()
        df_resultado.columns.name = None
        
        df_resultado.to_csv(fr"./data\Validacao\{datetime.today().strftime('%d_%m_%Y')}_stack.csv", index = False)
        df_resultado[df_resultado["Ordem"].isin(self.lista_ordens)].to_csv(fr"./data\Validacao\{datetime.today().strftime('%d_%m_%Y')}_arraste_stack.csv", index = False)

    def tratament_original_format(self):
        self.df_final_orig = self.df_final_.copy()
                
        self.df_final_orig = self.df_final_orig.groupby(["Planejador", "Ordem", "File Date","Status"])[['Motivo Macro ord atraso', 'Motivo Micro ord atraso', 'Ação msg exc', 'Evidência msg exc']].first()
        self.df_final_orig = self.df_final_orig.reset_index()

        self.df_final_orig.to_csv(fr"./data\Validacao\{datetime.today().strftime('%d_%m_%Y')}_origin.csv", index = False)
        self.df_final_orig[self.df_final_orig["Ordem"].isin(self.lista_ordens)].to_csv(fr"./data\Validacao\{datetime.today().strftime('%d_%m_%Y')}_arraste_origin.csv", index = False)

if __name__ == "__main__":
    self = Valid()