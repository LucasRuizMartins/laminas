# AnaliseEstoque.py
import xlsxwriter
import pandas as pd
# Importar numpy caso você o utilize em alguma parte que não mostrou
import numpy as np 

class AnaliseEstoque:
    def __init__(self, path_estoque):
        """
        Inicializa a classe AnaliseEstoque e executa todos os cálculos necessários.

        Args:
            path_estoque (str): O caminho para o arquivo CSV ou Excel de entrada.
                                Deve conter as colunas:
                                'DATA_REFERENCIA', 'DATA_AQUISICAO', 'DATA_VENCIMENTO_ORIGINAL',
                                'VALOR_NOMINAL', 'VALOR_PRESENTE', 'VALOR_AQUISICAO',
                                'NOME_SACADO', 'TIPO_RECEBIVEL', 'PRAZO_ATUAL',
                                'SITUACAO_RECEBIVEL', 'TAXA_CESSAO', 'DOC_CEDENTE', 'NOME_CEDENTE'.
        """
        self.df_estoque = pd.DataFrame() # Inicializa como DataFrame vazio
        try:
            if path_estoque.endswith('.csv'):
                self.df_estoque = pd.read_csv(
                    path_estoque, 
                    encoding='ISO-8859-1',
                    on_bad_lines='skip', 
                    delimiter=';',
                    decimal=',', 
                    thousands='.',  
                    low_memory=False
                )
            elif path_estoque.endswith('.xlsx') or path_estoque.endswith('.xls'):
                self.df_estoque = pd.read_excel(path_estoque)
            else:
                print(f"Erro: Formato de arquivo não suportado para {path_estoque}. Suportados: .csv, .xlsx, .xls.")
                return # Sai do construtor se o formato não for suportado

            # Verifica se o DataFrame está vazio após o carregamento
            if self.df_estoque.empty:
                print(f"Aviso: O arquivo '{path_estoque}' foi carregado, mas está vazio ou não contém dados válidos.")
                self._reset_attributes_on_empty() # Reseta atributos se o DataFrame estiver vazio
                return # Sai do construtor

            self._preparar_dados()
            self._calcular_metricas_globais()
            self._calcular_metricas_mensais()
            self._calcular_metricas_prazo_taxa()
            self._calcular_periodos_vencimento()
            self.df_cedentes = self._agrupar_cedentes() # Agrupa cedentes (retorna DF com colunas formatadas como string)
            self.df_recebiveis = self._agrupar_recebivel()
            # ATENÇÃO: Adicionei esta chamada para que os atributos de métricas também sejam formatados
            # para uso direto na UI, se necessário.
            # Se você já faz isso em outro lugar, pode remover.
            self._formatar_atributos_para_exibicao()

        except Exception as e:
            print(f"Erro ao carregar ou processar o arquivo '{path_estoque}': {e}")
            self._reset_attributes_on_empty() # Reseta atributos em caso de erro

    def _reset_attributes_on_empty(self):
        """Define todos os atributos essenciais como N/A ou 0.0 se o DataFrame estiver vazio."""
        self.nome_fundo = "N/A"
        self.valor_nominal = 0.0
        self.valor_nominal_formatado = "N/A"
        self.valor_presente = 0.0
        self.valor_presente_formatado = "N/A"
        self.valor_aquisicao = 0.0
        self.valor_aquisicao_formatado = "N/A"
        self.cont_trasacoes = 0
        self.cont_trasacoes_formatado = "N/A"
        self.contrato_fisico = 0.0
        self.contrato_fisico_formatado = "N/A"
        self.data_ref = pd.Timestamp.now().replace(day=1) # Data padrão
        self.data_ref_formatada = self.data_ref.strftime("%d/%m/%Y")
        self.valor_aquisicao_mes = 0.0
        self.valor_aquisicao_mes_formatado = "N/A"
        self.qtd_aquisicao_mes = 0
        self.qtd_aquisicao_mes_formatado = "N/A"
        self.ticket_medio_mensal = 0.0
        self.ticket_medio_mensal_formatado = "N/A"
        self.prazo_medio_mensal = 0.0
        self.prazo_medio_mensal_formatado = "N/A"
        self.taxa_media_mes = 0.0
        self.taxa_media_mes_formatada = "N/A" # Taxa é formatada como %
        
        # Atributos de prazo
        self.a_vencer_0_30 = 0.0
        self.a_vencer_0_30_formatado = "N/A"
        self.a_vencer_31_60 = 0.0
        self.a_vencer_31_60_formatado = "N/A"
        self.a_vencer_61_90 = 0.0
        self.a_vencer_61_90_formatado = "N/A"
        self.a_vencer_91_180 = 0.0
        self.a_vencer_91_180_formatado = "N/A"
        self.a_vencer_181_365 = 0.0
        self.a_vencer_181_365_formatado = "N/A"
        self.a_vencer_acima_365 = 0.0
        self.a_vencer_acima_365_formatado = "N/A"

        self.vencido_0_30 = 0.0
        self.vencido_0_30_formatado = "N/A"
        self.vencido_31_60 = 0.0
        self.vencido_31_60_formatado = "N/A"
        self.vencido_61_90 = 0.0
        self.vencido_61_90_formatado = "N/A"
        self.vencido_91_180 = 0.0
        self.vencido_91_180_formatado = "N/A"
        self.vencido_181_365 = 0.0
        self.vencido_181_365_formatado = "N/A"
        self.vencido_acima_365 = 0.0
        self.vencido_acima_365_formatado = "N/A"

        self.df_cedentes = pd.DataFrame(columns=['DOC_CEDENTE', 'NOME_CEDENTE', 'VALOR_PRESENTE', '%']) # DataFrame vazio de cedentes
        self.df_recebiveis = pd.DataFrame(columns=['TIPO_RECEBIVEL', 'VALOR_PRESENTE', 'VALOR_NOMINAL','VALOR_AQUISICAO']) # DataFrame vazio de cedentes

    def _format_number_br(self, value):
        """Formata um número para o padrão monetário brasileiro."""
        return f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def _format_percentage(self, value):
        """Formata um valor para percentual brasileiro."""
        return f"{value*100:,.2f}%".replace(",", "X").replace(".", ",").replace("X", ".")

    def _formatar_atributos_para_exibicao(self):
        """Formata todos os atributos numéricos para strings para exibição na UI."""
        self.valor_nominal_formatado = self._format_number_br(self.valor_nominal)
        self.valor_presente_formatado = self._format_number_br(self.valor_presente)
        self.valor_aquisicao_formatado = self._format_number_br(self.valor_aquisicao)
        self.cont_trasacoes_formatado = f"{int(self.cont_trasacoes):,}".replace(",", ".")
        self.contrato_fisico_formatado = self._format_number_br(self.contrato_fisico)
        self.data_ref_formatada = self.data_ref.strftime("%d/%m/%Y")
        self.valor_aquisicao_mes_formatado = self._format_number_br(self.valor_aquisicao_mes)
        self.qtd_aquisicao_mes_formatado = f"{int(self.qtd_aquisicao_mes):,}".replace(",", ".")
        self.ticket_medio_mensal_formatado = self._format_number_br(self.ticket_medio_mensal)
        self.prazo_medio_mensal_formatado = f"{self.prazo_medio_mensal:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        self.taxa_media_mes_formatada = self._format_percentage(self.taxa_media_mes)

        self.a_vencer_0_30_formatado = self._format_number_br(self.a_vencer_0_30)
        self.a_vencer_31_60_formatado = self._format_number_br(self.a_vencer_31_60)
        self.a_vencer_61_90_formatado = self._format_number_br(self.a_vencer_61_90)
        self.a_vencer_91_180_formatado = self._format_number_br(self.a_vencer_91_180)
        self.a_vencer_181_365_formatado = self._format_number_br(self.a_vencer_181_365)
        self.a_vencer_acima_365_formatado = self._format_number_br(self.a_vencer_acima_365)

        self.vencido_0_30_formatado = self._format_number_br(self.vencido_0_30)
        self.vencido_31_60_formatado = self._format_number_br(self.vencido_31_60)
        self.vencido_61_90_formatado = self._format_number_br(self.vencido_61_90)
        self.vencido_91_180_formatado = self._format_number_br(self.vencido_91_180)
        self.vencido_181_365_formatado = self._format_number_br(self.vencido_181_365)
        self.vencido_acima_365_formatado = self._format_number_br(self.vencido_acima_365)

    def _preparar_dados(self):
        """Converte as colunas de data para o formato datetime e valores numéricos."""
        for col in ['DATA_REFERENCIA', 'DATA_AQUISICAO', 'DATA_VENCIMENTO_ORIGINAL']:
            self.df_estoque[col] = pd.to_datetime(self.df_estoque[col], dayfirst=True, errors='coerce')
        
        for col in ['VALOR_NOMINAL', 'VALOR_PRESENTE', 'VALOR_AQUISICAO', 'PRAZO_ATUAL', 'TAXA_CESSAO']:
            self.df_estoque[col] = pd.to_numeric(self.df_estoque[col], errors='coerce').fillna(0)


    def _calcular_metricas_globais(self):
        """Calcula métricas agregadas gerais do estoque."""
        self.nome_fundo = self.df_estoque['NOME_FUNDO'].unique()[0]
        self.valor_nominal = self.df_estoque['VALOR_NOMINAL'].sum()
        self.valor_presente = self.df_estoque['VALOR_PRESENTE'].sum()
        self.valor_aquisicao = self.df_estoque['VALOR_AQUISICAO'].sum()
        self.cont_trasacoes = self.df_estoque['NOME_SACADO'].count()
        # Garante que 'TIPO_RECEBIVEL' exista antes de filtrar
        if 'TIPO_RECEBIVEL' in self.df_estoque.columns:
            self.contrato_fisico = self.df_estoque.query("TIPO_RECEBIVEL == 'Contrato Fisico'")['VALOR_AQUISICAO'].sum()
        else:
            self.contrato_fisico = 0.0

    def _calcular_metricas_mensais(self):
        """Calcula métricas relacionadas ao mês de referência."""
        if not self.df_estoque.empty and 'DATA_REFERENCIA' in self.df_estoque.columns:
            self.data_ref = self.df_estoque['DATA_REFERENCIA'].max() # Pega a data de referência mais recente
        else:
            self.data_ref = pd.Timestamp.now().replace(day=1) # Valor padrão se df estiver vazio ou coluna ausente

        self.data_inicio = self.data_ref.replace(day=1)

        # Filtro para o mês de aquisição
        df_mes_aquisicao = self.df_estoque[
            (self.df_estoque['DATA_AQUISICAO'] >= self.data_inicio) & 
            (self.df_estoque['DATA_AQUISICAO'] < (self.data_inicio + pd.DateOffset(months=1)))
        ]

        self.valor_aquisicao_mes = df_mes_aquisicao['VALOR_AQUISICAO'].sum()
        self.qtd_aquisicao_mes = df_mes_aquisicao['VALOR_AQUISICAO'].count()

        if self.qtd_aquisicao_mes > 0:
            self.ticket_medio_mensal = self.valor_aquisicao_mes / self.qtd_aquisicao_mes
        else:
            self.ticket_medio_mensal = 0.0

    def _calcular_metricas_prazo_taxa(self):
        """Calcula prazo médio e taxa média."""
        # Garante que PRAZO_MEDIO e TAXA_MEDIA sejam calculados antes da soma
        # Verificando se as colunas existem e não são nulas antes de operar
        if not self.df_estoque.empty and 'DATA_VENCIMENTO_ORIGINAL' in self.df_estoque.columns and \
           'DATA_AQUISICAO' in self.df_estoque.columns and 'VALOR_AQUISICAO' in self.df_estoque.columns:
            
            # Garante que as datas são datetime para a subtração
            temp_df = self.df_estoque[
                self.df_estoque['DATA_VENCIMENTO_ORIGINAL'].notna() & 
                self.df_estoque['DATA_AQUISICAO'].notna() &
                (self.df_estoque['VALOR_AQUISICAO'] > 0) # Considera apenas transações com valor
            ].copy()

            if not temp_df.empty:
                temp_df['PRAZO_DIAS'] = (temp_df['DATA_VENCIMENTO_ORIGINAL'] - temp_df['DATA_AQUISICAO']).dt.days
                self.prazo_medio_mensal = (temp_df['PRAZO_DIAS'] * temp_df['VALOR_AQUISICAO']).sum()
                
                if self.valor_aquisicao > 0:
                    self.prazo_medio_mensal = (self.prazo_medio_mensal / self.valor_aquisicao) / 30
                else:
                    self.prazo_medio_mensal = 0.0
            else:
                self.prazo_medio_mensal = 0.0
        else:
            self.prazo_medio_mensal = 0.0

        if not self.df_estoque.empty and 'TAXA_CESSAO' in self.df_estoque.columns and 'VALOR_AQUISICAO' in self.df_estoque.columns:
            df_mes_aquisicao = self.df_estoque[
                (self.df_estoque['DATA_AQUISICAO'] >= self.data_inicio) & 
                (self.df_estoque['DATA_AQUISICAO'] < (self.data_inicio + pd.DateOffset(months=1))) &
                (self.df_estoque['VALOR_AQUISICAO'] > 0) # Considera apenas transações com valor para taxa
            ].copy()

            if not df_mes_aquisicao.empty:
                taxa_media_mes_soma = (df_mes_aquisicao['TAXA_CESSAO'] * df_mes_aquisicao['VALOR_AQUISICAO']).sum()
                valor_aquisicao_mes_calc = df_mes_aquisicao['VALOR_AQUISICAO'].sum()

                if valor_aquisicao_mes_calc > 0:
                    self.taxa_media_mes = taxa_media_mes_soma / valor_aquisicao_mes_calc
                else:
                    self.taxa_media_mes = 0.0
            else:
                self.taxa_media_mes = 0.0
        else:
            self.taxa_media_mes = 0.0


    def _calcular_periodos_vencimento(self):
        """Calcula os valores a vencer e vencidos em diferentes faixas de prazo."""
        # Se as colunas essenciais não existirem ou o DF estiver vazio, define como 0
        if self.df_estoque.empty or 'PRAZO_ATUAL' not in self.df_estoque.columns or 'SITUACAO_RECEBIVEL' not in self.df_estoque.columns or 'VALOR_PRESENTE' not in self.df_estoque.columns:
            self.a_vencer_0_30 = 0.0; self.a_vencer_31_60 = 0.0; self.a_vencer_61_90 = 0.0
            self.a_vencer_91_180 = 0.0; self.a_vencer_181_365 = 0.0; self.a_vencer_acima_365 = 0.0
            self.vencido_0_30 = 0.0; self.vencido_31_60 = 0.0; self.vencido_61_90 = 0.0
            self.vencido_91_180 = 0.0; self.vencido_181_365 = 0.0; self.vencido_acima_365 = 0.0
            return

        # A VENCER
        self.a_vencer_0_30 = self.df_estoque.query("PRAZO_ATUAL >= 0 and PRAZO_ATUAL <= 30 and SITUACAO_RECEBIVEL == 'A vencer'")['VALOR_PRESENTE'].sum()
        self.a_vencer_31_60 = self.df_estoque.query("PRAZO_ATUAL >= 31 and PRAZO_ATUAL <= 60 and SITUACAO_RECEBIVEL == 'A vencer'")['VALOR_PRESENTE'].sum()
        self.a_vencer_61_90 = self.df_estoque.query("PRAZO_ATUAL >= 61 and PRAZO_ATUAL <= 90 and SITUACAO_RECEBIVEL == 'A vencer'")['VALOR_PRESENTE'].sum()
        self.a_vencer_91_180 = self.df_estoque.query("PRAZO_ATUAL >= 91 and PRAZO_ATUAL <= 180 and SITUACAO_RECEBIVEL == 'A vencer'")['VALOR_PRESENTE'].sum()
        self.a_vencer_181_365 = self.df_estoque.query("PRAZO_ATUAL >= 181 and PRAZO_ATUAL <= 365 and SITUACAO_RECEBIVEL == 'A vencer'")['VALOR_PRESENTE'].sum()
        self.a_vencer_acima_365 = self.df_estoque.query("PRAZO_ATUAL > 365 and SITUACAO_RECEBIVEL == 'A vencer'")['VALOR_PRESENTE'].sum()

        # VENCIDOS
        self.vencido_0_30 = self.df_estoque.query("PRAZO_ATUAL < 0 and PRAZO_ATUAL >= -30 and SITUACAO_RECEBIVEL == 'Vencido'")['VALOR_PRESENTE'].sum()
        self.vencido_31_60 = self.df_estoque.query("PRAZO_ATUAL < -30 and PRAZO_ATUAL >= -60 and SITUACAO_RECEBIVEL == 'Vencido'")['VALOR_PRESENTE'].sum()
        self.vencido_61_90 = self.df_estoque.query("PRAZO_ATUAL < -60 and PRAZO_ATUAL >= -90 and SITUACAO_RECEBIVEL == 'Vencido'")['VALOR_PRESENTE'].sum()
        self.vencido_91_180 = self.df_estoque.query("PRAZO_ATUAL < -90 and PRAZO_ATUAL >= -180 and SITUACAO_RECEBIVEL == 'Vencido'")['VALOR_PRESENTE'].sum()
        self.vencido_181_365 = self.df_estoque.query("PRAZO_ATUAL < -180 and PRAZO_ATUAL >= -365 and SITUACAO_RECEBIVEL == 'Vencido'")['VALOR_PRESENTE'].sum()
        self.vencido_acima_365 = self.df_estoque.query("PRAZO_ATUAL < -365 and SITUACAO_RECEBIVEL == 'Vencido'")['VALOR_PRESENTE'].sum()

    def _agrupar_cedentes(self):
        """
        Agrupa o DataFrame por cedente e calcula o valor presente total e o percentual.
        Retorna um novo DataFrame com os cedentes agrupados, com valores numéricos
        e colunas formatadas para exibição.
        """
        required_cols = ['DOC_CEDENTE', 'VALOR_PRESENTE', 'NOME_CEDENTE']
        if not all(col in self.df_estoque.columns for col in required_cols) or self.df_estoque.empty:
            print("Aviso: Colunas necessárias para agrupar cedentes não encontradas ou DataFrame vazio. Retornando DataFrame vazio.")
            # Retorna um DataFrame vazio com as colunas esperadas
            return pd.DataFrame(columns=required_cols + ['VALOR_PRESENTE_FORMATADO', '%_FORMATADO'])

        cedentes = self.df_estoque[required_cols].copy()
        cedentes['VALOR_PRESENTE'] = pd.to_numeric(cedentes['VALOR_PRESENTE'], errors='coerce').fillna(0)

        cedentes_agrupados = cedentes.groupby('DOC_CEDENTE').agg(
            VALOR_PRESENTE=('VALOR_PRESENTE', 'sum'),
            NOME_CEDENTE=('NOME_CEDENTE', 'first')
        ).reset_index()

        # Calcula o percentual
        if self.valor_presente > 0:
            cedentes_agrupados['%'] = round(cedentes_agrupados['VALOR_PRESENTE'] / self.valor_presente,2)
        else:
            cedentes_agrupados['%'] = 0.0

        # Formata as colunas para exibição
        cedentes_agrupados['VALOR_PRESENTE_FORMATADO'] = cedentes_agrupados['VALOR_PRESENTE'].apply(self._format_number_br)
        cedentes_agrupados['%_FORMATADO'] = (cedentes_agrupados['%'].astype(float) * 100).map('{:.0f}'.format)
        #cedentes_agrupados['%_FORMATADO'] = cedentes_agrupados['%'].map('{:.2f}'.format) * 100 # Formato de percentual com 4 casas

        # Mantenha as colunas originais numéricas se precisar delas para exportação
        # e as formatadas para exibição na UI
        # Não renomeie as colunas originais aqui para facilitar a exportação abaixo.
        return cedentes_agrupados
    
    
    def _agrupar_recebivel(self):
        """
        Agrupa o DataFrame por tipo de recebivel e calcula o valor presente total e o percentual.
        Retorna um novo DataFrame com os tipo de recebiveis agrupados, com valores numéricos
        e colunas formatadas para exibição.
        """
        required_cols = ['TIPO_RECEBIVEL', 'VALOR_PRESENTE', 'VALOR_NOMINAL','VALOR_AQUISICAO']
        if not all(col in self.df_estoque.columns for col in required_cols) or self.df_estoque.empty:
            print("Aviso: Colunas necessárias para agrupar tipo de recebiveis não encontradas ou DataFrame vazio. Retornando DataFrame vazio.")
            # Retorna um DataFrame vazio com as colunas esperadas
            return pd.DataFrame(columns=required_cols + ['VALOR_PRESENTE_FORMATADO', 'VALOR_NOMINAL_FORMATADO','VALOR_AQUISICAO_FORMATADO'])

        recebiveis = self.df_estoque[required_cols].copy()
        recebiveis['VALOR_PRESENTE'] = pd.to_numeric(recebiveis['VALOR_PRESENTE'], errors='coerce').fillna(0)
        recebiveis['VALOR_NOMINAL'] = pd.to_numeric(recebiveis['VALOR_NOMINAL'], errors='coerce').fillna(0)
        recebiveis['VALOR_AQUISICAO'] = pd.to_numeric(recebiveis['VALOR_AQUISICAO'], errors='coerce').fillna(0)

        recebiveis_agrupados = recebiveis.groupby('TIPO_RECEBIVEL').agg(
            VALOR_PRESENTE=('VALOR_PRESENTE', 'sum'),
            VALOR_NOMINAL=('VALOR_NOMINAL', 'sum'),
            VALOR_AQUISICAO=('VALOR_AQUISICAO', 'sum'),
        ).reset_index()
        # Formata as colunas para exibição
        recebiveis_agrupados['VALOR_PRESENTE_FORMATADO'] = recebiveis_agrupados['VALOR_PRESENTE'].apply(self._format_number_br)
        recebiveis_agrupados['VALOR_NOMINAL_FORMATADO'] = recebiveis_agrupados['VALOR_NOMINAL'].apply(self._format_number_br)
        recebiveis_agrupados['VALOR_AQUISICAO_FORMATADO'] = recebiveis_agrupados['VALOR_AQUISICAO'].apply(self._format_number_br)

        # Mantenha as colunas originais numéricas se precisar delas para exportação
        # e as formatadas para exibição na UI
        # Não renomeie as colunas originais aqui para facilitar a exportação abaixo.
        return recebiveis_agrupados


    def obter_metricas_sumario(self):
        """Retorna um dicionário com as principais métricas calculadas, já formatadas."""
        return {
            "Valor Nominal Total": self.valor_nominal_formatado,
            "Valor Presente Total": self.valor_presente_formatado,
            "Valor Aquisição Total": self.valor_aquisicao_formatado,
            "Contagem de Transações": self.cont_trasacoes_formatado,
            "Contrato Físico (Valor Aquisição)": self.contrato_fisico_formatado,
            "Data de Referência": self.data_ref_formatada,
            "Valor Aquisição no Mês": self.valor_aquisicao_mes_formatado,
            "Quantidade Aquisição no Mês": self.qtd_aquisicao_mes_formatado,
            "Ticket Médio Mensal": self.ticket_medio_mensal_formatado,
            "Prazo Médio Mensal (dias/30)": self.prazo_medio_mensal_formatado,
            "Taxa Média do Mês": self.taxa_media_mes_formatada,
        }

    def obter_distribuicao_prazos(self):
        """Retorna um dicionário com a distribuição de prazos a vencer e vencidos, já formatados."""
        return {
            "A Vencer 0-30 dias": self.a_vencer_0_30_formatado,
            "A Vencer 31-60 dias": self.a_vencer_31_60_formatado,
            "A Vencer 61-90 dias": self.a_vencer_61_90_formatado,
            "A Vencer 91-180 dias": self.a_vencer_91_180_formatado,
            "A Vencer 181-365 dias": self.a_vencer_181_365_formatado,
            "A Vencer Acima de 365 dias": self.a_vencer_acima_365_formatado,
            "Vencido 0-30 dias": self.vencido_0_30_formatado,
            "Vencido 31-60 dias": self.vencido_31_60_formatado,
            "Vencido 61-90 dias": self.vencido_61_90_formatado,
            "Vencido 91-180 dias": self.vencido_91_180_formatado,
            "Vencido 181-365 dias": self.vencido_181_365_formatado,
            "Vencido Acima de 365 dias": self.vencido_acima_365_formatado,
        }

    def obter_cedentes_agrupados(self):
        return self.df_cedentes 
                                
    def obter_recebiveis_agrupados(self):
        return self.df_recebiveis 

    # Novo método para exportar os dados para Excel
    def exportar_para_excel(self, output_path: str):
        """
        Exporta as métricas de sumário, a distribuição de prazos e o DataFrame de cedentes agrupados
        para um único arquivo Excel com abas diferentes. Não inclui o DataFrame de estoque completo.

        Args:
            output_path (str): O caminho completo para salvar o arquivo Excel (ex: "relatorio.xlsx").
        """
        try:
            with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
                # 1. Exportar Métricas de Sumário
                # Usamos os atributos numéricos diretos da classe, não as strings formatadas para Flet,
                # para que o Excel possa tratá-los como números.
                sumario_data = {
                    "Métrica": [
                        "Nome Fundo",
                        "Data de Referência",
                        "Valor Nominal Total",
                        "Valor Presente Total",
                        "Valor Aquisição Total",
                        "Contagem de Transações",
                        "Contrato Físico (Valor Aquisição)",                        
                        "Valor Aquisição no Mês",
                        "Quantidade Aquisição no Mês",
                        "Ticket Médio Mensal",
                        "Prazo Médio Mensal (dias/30)",
                        "Taxa Média do Mês",
                        "a_vencer_0_30",
                        "a_vencer_31_60",
                        "a_vencer_61_90",
                        "a_vencer_91_180",
                        "a_vencer_181_365",
                        "a_vencer_acima_365",
                        "vencido_0_30",
                        "vencido_31_60",
                        "vencido_61_90",
                        "vencido_91_180",
                        "vencido_181_365",
                        "vencido_acima_365",
                        
                    ],
                    "Valor": [
                        self.nome_fundo,  
                        self.data_ref.strftime("%Y/%m/%d"), # Exporta a data em formato padrão
                        self.valor_nominal,
                        self.valor_presente,
                        self.valor_aquisicao,
                        self.cont_trasacoes,
                        self.contrato_fisico,                        
                        self.valor_aquisicao_mes,
                        self.qtd_aquisicao_mes,
                        self.ticket_medio_mensal,
                        self.prazo_medio_mensal,
                        self.taxa_media_mes, # Taxa como decimal, Excel pode formatar como %
                        self.a_vencer_0_30,
                        self.a_vencer_31_60,
                        self.a_vencer_61_90,
                        self.a_vencer_91_180,
                        self.a_vencer_181_365,
                        self.a_vencer_acima_365,
                        self.vencido_0_30,
                        self.vencido_31_60,
                        self.vencido_61_90,
                        self.vencido_91_180,
                        self.vencido_181_365,
                        self.vencido_acima_365,
                    ]
                }
                df_sumario = pd.DataFrame(sumario_data)
                # Opcional: Aplicar formatação numérica no Excel se desejar (requer workbook e format)
                df_sumario.to_excel(writer, sheet_name='Sumário de Métricas', index=False)

                # 2. Exportar Distribuição de Prazos
                #distribuicao_data = {
                   # "Período": [
                   #     "A Vencer 0-30 dias", "A Vencer 31-60 dias", "A Vencer 61-90 dias",
                   #     "A Vencer 91-180 dias", "A Vencer 181-365 dias", "A Vencer Acima de 365 dias",
                   #     "Vencido 0-30 dias", "Vencido 31-60 dias", "Vencido 61-90 dias",
                   #     "Vencido 91-180 dias", "Vencido 181-365 dias", "Vencido Acima de 365 dias",
                   # ],
                   # "Valor": [
                   #     self.a_vencer_0_30, self.a_vencer_31_60, self.a_vencer_61_90,
                   #     self.a_vencer_91_180, self.a_vencer_181_365, self.a_vencer_acima_365,
                  #      self.vencido_0_30, self.vencido_31_60, self.vencido_61_90,
                 #       self.vencido_91_180, self.vencido_181_365, self.vencido_acima_365,
                #    ]
               # }
               # df_distribuicao = pd.DataFrame(distribuicao_data)
               # df_distribuicao.to_excel(writer, sheet_name='Distribuição de Prazos', index=False)

                # 3. Exportar Cedentes Agrupados
                # Aqui você usa o DataFrame self.df_cedentes que já está calculado.
                # Ele deve conter as colunas numéricas 'VALOR_PRESENTE' e '%' para que o Excel
                # possa formatá-las corretamente como números/percentuais.
                if not self.df_cedentes.empty:
                    # Seleciona as colunas numéricas para exportação
                    df_export_cedentes = self.df_cedentes[[
                        'DOC_CEDENTE', 
                        'NOME_CEDENTE', 
                        'VALOR_PRESENTE', # A coluna numérica de Valor Presente
                        '%' # A coluna numérica de Percentual
                    ]].copy()
                    
                    # Opcional: Renomear as colunas para algo mais descritivo no Excel
                    df_export_cedentes.rename(columns={
                        'VALOR_PRESENTE': 'VALOR_PRESENTE (R$)',
                        '%': 'PERCENTUAL (%)'
                    }, inplace=True)

                    df_export_cedentes.to_excel(writer, sheet_name='Cedentes Agrupados', index=False)
                else:
                    pd.DataFrame({"Mensagem": ["Nenhum dado de cedente para exportar."]}).to_excel(writer, sheet_name='Cedentes Agrupados', index=False)
                    
                if not self.df_recebiveis.empty:
                    # Seleciona as colunas numéricas para exportação
                    df_export_recebiveis = self.df_recebiveis[[
                        'TIPO_RECEBIVEL',
                        'VALOR_PRESENTE', 
                        'VALOR_NOMINAL',
                        'VALOR_AQUISICAO' 
                    ]].copy()
                    
                    # Opcional: Renomear as colunas para algo mais descritivo no Excel
                    #df_export_recebiveis.rename(columns={
                    #    'TIPO_RECEBIVEL',
                    #    'VALOR_PRESENTE', 
                    #    'VALOR_NOMINAL',
                    #    'VALOR_AQUISICAO'
                    #}, inplace=True)

                    df_export_recebiveis.to_excel(writer, sheet_name='Recebiveis Agrupados', index=False)
                else:
                    pd.DataFrame({"Mensagem": ["Nenhum dado de Recebiveis para exportar."]}).to_excel(writer, sheet_name='Recebiveis Agrupados', index=False)

            print(f"Dados de resumo exportados com sucesso para: {output_path}")
            return True # Indica sucesso
        except Exception as e:
            print(f"Erro ao exportar dados de resumo para Excel: {e}")
            return False # Indica falha