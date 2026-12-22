import win32com.client
import pandas as pd
import numpy as np
import os
import datetime
import pythoncom
user_profile_path = os.path.expanduser("~")

class AnaliseListaFaltas:
    def __init__(self, mestre):
        self.path = os.getenv("ERP_DATA_DIR", "./data")
        # [Diretório de Rede Genérico]
        self.path_list_faltas = os.getenv("ERP_DATA_DIR", "./data") + "/Base_Faltas"
        # [Diretório de Rede Genérico]
        self.df_mestre = mestre.copy()

    def tratamento_basico(self):
        # self.df = pd.read_excel(os.path.join(self.path_list_faltas, "Lista de Faltas DEPM.xlsx"),
        #                         usecols=["Material", "Ordem", "Prazo", "Motivo", "Impacto"],
        #                         dtype=str,
        #                         engine="calamine")
        self.df = pd.read_csv(os.path.join(self.path_list_faltas, "Lista de Faltas DEPM.csv"),
                                usecols=["Material", "Ordem", "Prazo", "Motivo", "Impacto"],
                                dtype=str)
        
        self.df = self.df[self.df["Ordem"].isin(self.df_mestre["Ordem"].unique())]
        self.df = self.df[self.df["Impacto"] == "Impacto"]
        self.df["Prazo"] = pd.to_datetime(self.df["Prazo"], errors = 'coerce')

        lista_temp = []
        for ordem, table in self.df.groupby("Ordem"):
            lista_temp.append({
                "Ordem": ordem,
                "Material" : table["Material"].iloc[0],
                "Materiais": len(table["Material"]),
                "Prazo" : table["Prazo"].max()
            })

        # AQUI: não precisa de concat, o DataFrame já sai pronto
        self.df = pd.DataFrame(lista_temp)
        
        def gera_texto_impacto(row):
            prazo = "sem prazo" if pd.isnull(row['Prazo']) else row['Prazo'].strftime("%d/%m/%Y")
            if prazo != "sem prazo":
                if row['Materiais'] == 1:
                    return f"Ordem com {row['Material']} faltante, prazo de chegada '{prazo}'."
                else:
                    return f"Ordem com {row['Materiais']} materiais faltantes, prazo de chegada '{prazo}'."
            else:
                if row['Materiais'] == 1:
                    return f"Ordem com {row['Material']} faltante, sem prazo de chegada."
                else:
                    return f"Ordem com {row['Materiais']} materiais faltantes, sem prazo de chegada."
            
        self.df["Texto ListaFaltas"] = self.df.apply(gera_texto_impacto, axis=1)
    
    def preenche_dados(self):
        # self.df_MestreOrdensFinal = pd.read_excel(os.path.join(self.path, "BasesFinaisConsulta", "MestreOrdens.xlsx"))

        # df_master = pd.read_excel(
        #     os.path.join(self.path, "BasesFinaisConsulta", "MestreOrdens.xlsx"),
        #     dtype={"Ordem" : str}
        # )

        # 2) mapeamento texto→ordem
        map_texto = self.df.set_index("Ordem")["Texto ListaFaltas"]

        mask_evid = (
            self.df_mestre["Ordem"].isin(map_texto.index) &
            self.df_mestre["Msg 07"].notna() &
            self.df_mestre["Msg 10"].isna() &
            self.df_mestre["Msg 15"].isna() &
            self.df_mestre["Msg 20"].isna() &
            self.df_mestre["Evidência msg exc"].isna()    # <— só onde está em branco
        )
        self.df_mestre.loc[mask_evid, "Evidência msg exc"] = (
            self.df_mestre.loc[mask_evid, "Ordem"].map(map_texto)
        )

        mask_acao = (
            self.df_mestre["Evidência msg exc"].str.contains("Ordem", na = False) &
            self.df_mestre["Ação msg exc"].isna()         # <— só onde está em branco
        )
        self.df_mestre.loc[mask_acao, "Ação msg exc"] = "Follow-up arraste"

        self.df_MestreOrdensFinal = self.df_mestre

if __name__ == "__main__":
    pass



