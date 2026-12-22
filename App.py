from loader.load_data import LoadData

from sap.automacao_SAP import ExtracaoSAP

from trataments.MsgExc import MensagemExcecao
from trataments.NaoConformidade import QualityControlProcessor
from trataments.Coois import COOIS
from trataments.caracteristicasObras import ProjectCharacteristicsProcessor
from trataments.TratamentoResponsaveis import TrataResponsavel
from trataments.MestreOrdens import MestreOrdens

from preenchimentos.PreenchimentoMsgPlanoCorte import AnalisePlanoCorte
from preenchimentos.PreenchimentoMsgListaFaltas import AnaliseListaFaltas
from preenchimentos.PreenchimentoDataReproPassado import DataReprogramacaoPassado
from preenchimentos.PreenchimentoStatusCNPA import StatusCNPA                     

from util import logger_helper as logger_
from util import excel_util as util
log = logger_.LOGGER(logger_name = "Controle Mestre de Ordens")


class App:
    try:
        """
        Código com o agrupamento das lógicas referentes a extração, tratamento, históricos e emails de todas as ordens da coois e seus dados pertinentes
        """
        ## EXTRAÇÃO E CARREGAMENTO DAS BASES ###
        auto_sap = ExtracaoSAP(log)
        auto_sap.abre_sap()
        auto_sap.executor()
        log.info("Dados extraídos e atualizados")

        ## Temporariamente gera as bases em viriáveis (depois vai ser chamado internamente nas funções)
        loader = LoadData()

        ## Tratamento de COOIS
        coois = COOIS(loader.load_coois().df, loader.load_prps().df, loader.load_coois_comp().df)
        coois.date_normalizer()
        coois.define_responsavel()
        coois.file_generetor()
        df_coois = coois.df_coois
        log.info("Tratamento de dados - COOIS", _print = True)

        ## Tratamento de Mensagem de exceção
        util.fecha_excel()
        msg = MensagemExcecao(loader.load_exception_messages().df)
        msg.data_normalizer()
        msg.msg_exc_tratament()
        msg.gera_hist_sap()
        msg.define_deadline()
        msg.stack_base()
        msg.gera_base_prazos()
        msg.file_generetor()
        df_msg_exc = msg.df_stack
        log.info("Tratamento de dados - MSG EXC", _print = True)

        ## Tratamento de bases da qualidade com QCRs
        quality_claims = QualityControlProcessor(loader.load_quality_claims().df, loader.load_coois().df)
        quality_claims.data_normalizer()
        quality_claims.file_generetor()
        df_quality_claims = quality_claims.df_quality_claims
        log.info("Tratamento de dados - Qualidade", _print = True)

        ## Tratamento de bases com características das obras
        project_char = ProjectCharacteristicsProcessor(loader.load_project_characteristics().df)
        project_char.data_normalize()
        project_char.file_generetor()
        df_project_characteristics = project_char.df_project_characteristics
        log.info("Tratamento de dados - Projetos", _print = True)

        ## Leitura e tratamento das bases dos planejadores
        trat_resp = TrataResponsavel()
        trat_resp.agrega_dados()
        trat_resp.analise_ordem_atraso_x_msn_exc()
        trat_resp.data_types()
        trat_resp.salva_hist_completo()
        df_responsaveis = trat_resp.retorna_ordens_pendentes()
        log.info("Tratamento de dados - Responsáveis", _print = True)

        ## Agrupa arquivos e gera base agrupada 
        mestre = MestreOrdens(df_coois, df_msg_exc, df_project_characteristics, loader.load_mara().df, df_responsaveis, log.logger)
        mestre.agrupador()
        mestre.agrupa_hist_novos_dados()
        mestre.regre_negocio()
        mestre.define_status()
        mestre.bata_trataments()
        mestre.ajusta_preenchimentos()
        mestre.valida_tratamentos()
        log.info("Tratamento de dados - Mestre de Ordens, dados agrupados", _print = True)

        ### Preenchimento de msg de exc e na lista de faltas
        lista_faltas = AnaliseListaFaltas(mestre.df_new)
        lista_faltas.tratamento_basico()
        lista_faltas.preenche_dados()
        log.info("Preenchimento automático - Lista de faltas", _print = True)

        ### Preenchimento de msg de exc com Data de Reprogramação no passado
        repro_passado = DataReprogramacaoPassado(lista_faltas.df_MestreOrdensFinal)
        repro_passado.preenche_dados()
        log.info("Preenchimento automático - Reprogramacao Passado", _print = True)
        
        ### Preenchimento de msg de exc com status de ordem CNPA (impossivel modificar a data)
        status_cnpa = StatusCNPA(repro_passado.df_mestre)
        status_cnpa.preenche_dados()
        log.info("Preenchimento automático - Status CNPA", _print = True)
        
        ### Preenchimento de msg de exc com plano de corte ativo
        plano_corte = AnalisePlanoCorte(status_cnpa.df_mestre)
        plano_corte.le_historico_planos()
        plano_corte.regra_negocio()
        plano_corte.gera_base_consulta()
        try:
            plano_corte.extrai_planos(0)
            plano_corte.tratamento_basico()
            plano_corte.agrega_plano_hist()
            plano_corte.gera_hist()
            plano_corte.preenche_dados()
            log.info("Preenchimento automático - Plano de Corte", _print = True)
            mestre.save(plano_corte.df_MestreOrdensFinal)
        except:
            mestre.save(status_cnpa.df_mestre)
        log.info("Tratamento de dados - Mestre de Ordens", _print = True)
    except Exception as e:
        log.error(f"Erro gerado: {e}")

if __name__ == "__main__":
    App()
