import asyncio
import flet as ft
import pandas as pd
import numpy as np # Importar numpy para lidar com possíveis divisões por zero
from AnaliseEstoque import AnaliseEstoque
import numpy as np # Importe numpy se sua classe AnaliseEstoque o usa.



def main(page: ft.Page):
    page.theme_mode = ft.ThemeMode.DARK
    export_button_ref = ft.Ref[ft.ElevatedButton]()
    def format_number_br(value, is_currency=True):
        """
        Formata um número para o padrão brasileiro (separador de milhares: ponto, decimal: vírgula).
        Se is_currency=True, formata com 2 casas decimais.
        Se is_currency=False, formata como inteiro sem decimais.
        """

        if pd.isna(value) or value is None:
            return "N/A"

        if not isinstance(value, (int, float, np.integer, np.floating)):
            return str(value) 
        if is_currency:
            formatted = f"{value:,.2f}"
            return formatted.replace(",", "X").replace(".", ",").replace("X", ".")
        else:
            # Para contagens ou inteiros, formatar sem casas decimais
            formatted = f"{int(value):,}"
            return formatted.replace(",", ".")
    
    
    page.title = "Análise de Estoque de Recebíveis (Apenas Carga)"
    page.vertical_alignment = ft.MainAxisAlignment.START
    page.horizontal_alignment = ft.CrossAxisAlignment.START

    df_estoque_global = None

    selected_file_path_display = ft.TextField(
        label="Caminho do Arquivo Selecionado",
        read_only=True,
        width=700,
        expand=False,
        multiline=False,
    )

    a_vencer_0_30_display = ft.Text("A Vencer 0-30 dias: Aguardando...", size=12)
    a_vencer_31_60_display = ft.Text("A Vencer 31-60 dias: Aguardando...", size=12)
    a_vencer_61_90_display = ft.Text("A Vencer 61-90 dias: Aguardando...", size=12)
    a_vencer_91_180_display = ft.Text("A Vencer 91-180 dias: Aguardando...", size=12)
    a_vencer_181_365_display = ft.Text("A Vencer 181-365 dias: Aguardando...", size=12)
    a_vencer_acima_365_display = ft.Text("A Vencer acima de 365 dias: Aguardando...", size=12)
      
    vencido_0_30_display = ft.Text("Vencido 0-30 dias: Aguardando...", size=12)
    vencido_31_60_display = ft.Text("Vencido 31-60 dias: Aguardando...", size=12)
    vencido_61_90_display = ft.Text("Vencido 61-90 dias: Aguardando...", size=12)
    vencido_91_180_display = ft.Text("Vencido 91-180 dias: Aguardando...", size=12)
    vencido_181_365_display = ft.Text("Vencido 181-365 dias: Aguardando...", size=12)
    vencido_acima_365_display = ft.Text("Vencido acima de 365 dias: Aguardando...", size=12)
    
    valor_nominal_display = ft.Text("Valor Nominal : Aguardando...", size = 12)
    valor_presente_display = ft.Text("Valor Presente : Aguardando...", size = 12)
    valor_aquisicao_display = ft.Text("Valor Aquisição : Aguardando...", size = 12)
    valor_cont_sacados_display = ft.Text("Contagem Sacados : Aguardando...", size = 12)    
    
    valor_ticket_medio_display = ft.Text("Ticket Medio : Aguardando...", size = 12)
    valor_prazo_medio_display = ft.Text("Valor Médio : Aguardando...", size = 12)
    qtd_aquisicao_display = ft.Text("Quantidade aquisição : Aguardando...", size = 12)
    
    nome_fundo_display = ft.Text('Nome Fundo', size = 18)
    
    def on_file_save_result(e: ft.FilePickerResultEvent):
    # e.path contém o caminho completo e nome do arquivo escolhido pelo usuário
        if e.path:
            output_excel_path = e.path
            # Garante que a extensão .xlsx esteja presente
            if not output_excel_path.lower().endswith('.xlsx'):
                output_excel_path += '.xlsx'
            
            # 'df_estoque_global' é a instância da sua classe AnaliseEstoque
            if df_estoque_global:
                if df_estoque_global.exportar_para_excel(output_excel_path):
                    page.snack_bar = ft.SnackBar(
                        ft.Text(f"Dados exportados com sucesso para: {output_excel_path}"),
                        open=True
                    )
                else:
                    page.snack_bar = ft.SnackBar(
                        ft.Text("Erro ao exportar dados para Excel."),
                        open=True
                    )
            else:
                page.snack_bar = ft.SnackBar(
                    ft.Text("Nenhum dado para exportar. Carregue um arquivo primeiro."),
                    open=True
                )
        else:
            page.snack_bar = ft.SnackBar(
                ft.Text("Nenhum local de salvamento selecionado."),
                open=True
            )
        page.update()
    
    def get_selected_file_path(file_picker_result_event: ft.FilePickerResultEvent) -> str | None:
        if file_picker_result_event.files:
            return file_picker_result_event.files[0].path
        return None

    def on_dialog_result(e: ft.FilePickerResultEvent):
        nonlocal df_estoque_global
        file_path = get_selected_file_path(e)

        if file_path:
            selected_file_path_display.value = file_path
            print(f'File path retrieved: {file_path}')
            try:

                if file_path.endswith('.csv'):
                    df_estoque_global = AnaliseEstoque(file_path)
                    df_cedentes_agrupados = df_estoque_global.obter_cedentes_agrupados()
                    df_recebiveis_agrupados = df_estoque_global.obter_recebiveis_agrupados()
                    print("CSV loaded successfully!")
                    export_button_ref.current.disabled = False
                elif file_path.endswith('.xlsx') or file_path.endswith('.xls'):
                    df_estoque_global = AnaliseEstoque(file_path)
                    print("Excel loaded successfully!")
                else:
                    selected_file_path_display.value = "Formato de arquivo não suportado. Selecione .csv, .xlsx, ou .xls."
                    df_estoque_global = None
                    a_vencer_0_30_display.value = "A Vencer 0-30 dias: Erro de formato"
                    a_vencer_31_60_display.value = "A Vencer 31-60 dias: Erro de formato"
                    a_vencer_91_180_display.value = "A Vencer 91-180 dias: Erro de formato"
                    a_vencer_181_365_display.value =" A Vencer 181-365 dias: Erro de formato"
                    a_vencer_acima_365_display.value ="A Vencer acima de 365 dias: Erro de formato"

                    page.update()
                    return

                #print(f"DataFrame loaded. Info: {df_estoque_global.obter_distribuicao_prazos()}")
                
                if df_estoque_global:
                    a_vencer_0_30_display.value = f"A Vencer 0-30 dias: {format_number_br(df_estoque_global.a_vencer_0_30)}"
                    a_vencer_31_60_display.value = f"A Vencer 31-60 dias: {format_number_br(df_estoque_global.a_vencer_31_60)}"
                    a_vencer_61_90_display.value = f"A Vencer 61-90 dias: {format_number_br(df_estoque_global.a_vencer_61_90)}"
                    a_vencer_91_180_display.value = f"A Vencer 91-180 dias: {format_number_br(df_estoque_global.a_vencer_91_180)}"
                    a_vencer_181_365_display.value = f"A Vencer 181-365 dias: {format_number_br(df_estoque_global.a_vencer_181_365)}"
                    a_vencer_acima_365_display.value = f"A Vencer acima de 365 dias: {format_number_br(df_estoque_global.a_vencer_acima_365)}"
                    
                    vencido_0_30_display.value = f"A Vencer 0-30 dias: {format_number_br(df_estoque_global.vencido_0_30)}"
                    vencido_31_60_display.value = f"A Vencer 31-60 dias: {format_number_br(df_estoque_global.vencido_31_60)}"
                    vencido_61_90_display.value = f"A Vencer 61-90 dias: {format_number_br(df_estoque_global.vencido_61_90)}"
                    vencido_91_180_display.value = f"A Vencer 91-180 dias: {format_number_br(df_estoque_global.vencido_91_180)}"
                    vencido_181_365_display.value = f"A Vencer 181-365 dias: {format_number_br(df_estoque_global.vencido_181_365)}"
                    vencido_acima_365_display.value = f"A Vencer acima de 365 dias: {format_number_br(df_estoque_global.vencido_acima_365)}"
                    
                    valor_nominal_display.value = f"Valor Nominal : {format_number_br(df_estoque_global.valor_nominal)}"
                    valor_presente_display.value = f"Valor Presente : {format_number_br(df_estoque_global.valor_presente)}"
                    valor_aquisicao_display.value = f"Valor Aquisição : {format_number_br(df_estoque_global.valor_aquisicao)}"
                    valor_cont_sacados_display.value = f"Contagem Sacados : {format_number_br(df_estoque_global.cont_trasacoes)}"

                    valor_ticket_medio_display.value = f"Ticket Medio : {format_number_br(df_estoque_global.ticket_medio_mensal)}"
                    valor_prazo_medio_display.value = f"Valor Médio : {format_number_br(df_estoque_global.prazo_medio_mensal)}"
                    qtd_aquisicao_display.value = f"Quantidade aquisição : {format_number_br(df_estoque_global.qtd_aquisicao_mes)}"

                    nome_fundo_display.value = f"Fundo : {df_estoque_global.nome_fundo}"
                    
                    
             # --- ATUALIZA O DATATABLE DE CEDENTES ---
                    cedentes_data_table.rows.clear() # Sempre limpa as linhas antes de adicionar novas
                    
                    if not df_cedentes_agrupados.empty:
                        for index, row in df_cedentes_agrupados.iterrows():
                            cedentes_data_table.rows.append(
                                ft.DataRow(
                                    cells=[
                                        ft.DataCell(ft.Text(str(row['DOC_CEDENTE']))),
                                        ft.DataCell(ft.Text(str(row['NOME_CEDENTE']))),
                                        # Acesse as colunas JÁ FORMATADAS da sua classe AnaliseEstoque
                                        ft.DataCell(ft.Text(str(row['VALOR_PRESENTE_FORMATADO']))), 
                                        ft.DataCell(ft.Text(str(row['%_FORMATADO']))), 
                                    ]
                                )
                            )
                    else:
                        # Mensagem para quando não houver dados de cedentes
                        cedentes_data_table.rows.append(
                            ft.DataRow(
                                cells=[
                                    ft.DataCell(ft.Text("N/A")),
                                    ft.DataCell(ft.Text("Nenhum dado de cedente encontrado")),
                                    ft.DataCell(ft.Text("N/A")),
                                    ft.DataCell(ft.Text("N/A")),
                                ]
                            )
                        )

 # --- ATUALIZA O DATATABLE DE CEDENTES ---
                    recebiveis_data_table.rows.clear() # Sempre limpa as linhas antes de adicionar novas   
                    
                    if not df_cedentes_agrupados.empty:
                        for index, row in df_recebiveis_agrupados.iterrows():
                            recebiveis_data_table.rows.append(
                                ft.DataRow(
                                    cells=[
                                        ft.DataCell(ft.Text(str(row['TIPO_RECEBIVEL']))),
                                        ft.DataCell(ft.Text(str(row['VALOR_PRESENTE_FORMATADO']))),
                                        # Acesse as colunas JÁ FORMATADAS da sua classe AnaliseEstoque
                                        ft.DataCell(ft.Text(str(row['VALOR_NOMINAL_FORMATADO']))), 
                                        ft.DataCell(ft.Text(str(row['VALOR_AQUISICAO_FORMATADO']))), 
                                    ]
                                )
                            )
                    else:
                        # Mensagem para quando não houver dados de cedentes
                        recebiveis_data_table.rows.append(
                            ft.DataRow(
                                cells=[
                                    ft.DataCell(ft.Text("N/A")),
                                    ft.DataCell(ft.Text("N/A")),
                                    ft.DataCell(ft.Text("N/A")),
                                    ft.DataCell(ft.Text("N/A")),
                                ]
                            )
                        )

            except Exception as ex:
                selected_file_path_display.value = f"Erro ao carregar ou processar o arquivo: {ex}"
                df_estoque_global = None
                print(f"Erro detalhado: {ex}")
                a_vencer_0_30_display.value = "A Vencer 0-30 dias: Erro no carregamento"
                a_vencer_31_60_display.value = "A Vencer 31-60 dias: Erro no carregamento"
        else:
            selected_file_path_display.value = "Nenhum arquivo selecionado."
            df_estoque_global = None
            print("Nenhum arquivo selecionado.")
            a_vencer_0_30_display.value = "A Vencer 0-30 dias: Nenhum arquivo"
            a_vencer_31_60_display.value = "A Vencer 31-60 dias: Nenhum arquivo"

        page.update() # IMPORTANT: Update the page to reflect changes

    file_picker = ft.FilePicker(on_result=on_dialog_result)
    page.overlay.append(file_picker)
    
    file_picker_save = ft.FilePicker(on_result=on_file_save_result)
    page.overlay.append(file_picker_save) # Adicione ao overlay da página

    select_file_button = ft.ElevatedButton(
        text="Select File",
        icon=ft.Icons.FOLDER_OPEN,
        on_click=lambda _: file_picker.pick_files(
            allow_multiple=False,
            allowed_extensions=["csv", "xlsx", "xls"]
        ),
    )
    file_selection_row = ft.Row(
    [
        ft.ElevatedButton(
            "Selecionar Arquivo",
            icon=ft.Icons.UPLOAD_FILE,
            on_click=lambda _: file_picker.pick_files(
                allow_multiple=False,
                allowed_extensions=["csv", "xlsx", "xls"]
            ),
        ),
        selected_file_path_display,
        # NOVO BOTÃO DE EXPORTAR
        ft.ElevatedButton(
            "Exportar para Excel",
            icon=ft.Icons.DOWNLOAD,
            # Abre o diálogo de salvamento de arquivo
            on_click=lambda _: file_picker_save.save_file(
                file_name="relatorio_analise.xlsx",
                allowed_extensions=["xlsx"]
            ),
            disabled=True, # Começa desabilitado, habilita após carregar um arquivo
            ref=export_button_ref # Adicione uma referência para habilitar/desabilitar
        )
    ],
    alignment=ft.MainAxisAlignment.START,
)
    title_row = [
        ft.Container(height=10),
        ft.Container(height=20), # Espaçador
        ft.Container(height=10),
        nome_fundo_display,
        
    ]
    
    general_row = [
        ft.Container(height=10),
        ft.Container(height=20), # Espaçador
        ft.Text("Informações", size=20, weight=ft.FontWeight.BOLD),
        ft.Container(height=10),
        valor_nominal_display,
        valor_presente_display ,
        valor_aquisicao_display,
        valor_cont_sacados_display,
        valor_ticket_medio_display,
        valor_prazo_medio_display,
        qtd_aquisicao_display,
    ]
    
    first_column_content = [
        ft.Container(height=10),
        ft.Container(height=20), # Espaçador
        ft.Text("A Vencer", size=20, weight=ft.FontWeight.BOLD),
        ft.Container(height=10),
        a_vencer_0_30_display,
        a_vencer_31_60_display,
        a_vencer_61_90_display,
        a_vencer_91_180_display,
        a_vencer_181_365_display,
        a_vencer_acima_365_display,
    ]
    second_column_content = [
        ft.Container(height=10),
        ft.Container(height=20), 
        ft.Text("Vencido", size=20, weight=ft.FontWeight.BOLD),
        ft.Container(height=10),
        vencido_0_30_display,
        vencido_31_60_display,
        vencido_61_90_display,
        vencido_91_180_display,
        vencido_181_365_display,
        vencido_acima_365_display,
    ]
    
    cedentes_data_table = ft.DataTable(
    columns=[
        ft.DataColumn(ft.Text("CNPJ Cedente")),
        ft.DataColumn(ft.Text("Nome Cedente")),
        ft.DataColumn(ft.Text("Valor Presente")),
        ft.DataColumn(ft.Text("%")),
    ],
    rows=[], # As linhas serão preenchidas dinamicamente
    border=ft.border.all(2, ft.Colors.BLACK),
    border_radius=ft.border_radius.all(10),
    vertical_lines=ft.BorderSide(1),# ft.Colors.GREY_300),
    horizontal_lines=ft.BorderSide(1),#, ft.Colors.GREY_300),
    sort_column_index=0, # Coluna padrão para ordenação
    sort_ascending=True,
    heading_row_color=ft.Colors.BLACK,
    heading_row_height=40,
    data_row_max_height=30,
    data_row_min_height=30,
    #show_checkboxes=False, # Se você não precisa de checkboxes nas linhas
    divider_thickness=0.5,
    column_spacing=20,
    expand=True, # Permitir que a tabela se expanda para preencher o espaço
)
    
    recebiveis_data_table = ft.DataTable( 
    columns=[
        ft.DataColumn(ft.Text("TIPO_RECEBIVEL")),
        ft.DataColumn(ft.Text("VALOR_PRESENTE")),
        ft.DataColumn(ft.Text("VALOR_NOMINAL")),
        ft.DataColumn(ft.Text("VALOR_AQUISICAO")),
    ],
    rows=[], # As linhas serão preenchidas dinamicamente
    border=ft.border.all(2, ft.Colors.BLACK),
    border_radius=ft.border_radius.all(10),
    vertical_lines=ft.BorderSide(1),# ft.Colors.GREY_300),
    horizontal_lines=ft.BorderSide(1),#, ft.Colors.GREY_300),
    sort_column_index=0, # Coluna padrão para ordenação
    sort_ascending=True,
    heading_row_color=ft.Colors.BLACK,
    heading_row_height=40,
    data_row_max_height=30,
    data_row_min_height=30,
    #show_checkboxes=False, # Se você não precisa de checkboxes nas linhas
    divider_thickness=0.5,
    column_spacing=20,
    expand=True, # Permitir que a tabela se expanda para preencher o espaço
)
    
    page.scroll = ft.ScrollMode.ADAPTIVE # Permite rolagem se o conteúdo for maior que a tela
    page.vertical_alignment = ft.CrossAxisAlignment.START # Alinha o conteúdo ao topo
    page.horizontal_alignment = ft.CrossAxisAlignment.START # Alinha o conteúdo à esquerda

    page.add(
       
        ft.Column(            
            [
                file_selection_row,
                ft.Container(height=20),
                 ft.Row(
                 title_row,
                alignment=ft.MainAxisAlignment.CENTER,
            ),

            ft.Container(height=20),
                ft.Row(
                    [                       
                        ft.Column(
                            general_row,
                            horizontal_alignment=ft.CrossAxisAlignment.START,
                            expand=True,
                        ),
                        ft.Container(width=50),
                        ft.Column(
                            first_column_content,
                            horizontal_alignment=ft.CrossAxisAlignment.START,
                            expand=True,
                        ),
                        ft.Container(width=50),
                        ft.Column(
                            second_column_content,
                            horizontal_alignment=ft.CrossAxisAlignment.START,
                            expand=True,
                        )
                    ],
                    vertical_alignment=ft.CrossAxisAlignment.START, 
                    expand=True, 
                ),  
            ft.Container(height=30), # Espaçador antes da tabela
            ft.Text("Cedentes Agrupados", size=20, weight=ft.FontWeight.BOLD),
            ft.Container(height=10),
            cedentes_data_table, # <--- ADICIONA A TABELA AQUI
            ft.Container(height=20), # Espaçador no final (opcional)      
            
            ft.Container(height=30), # Espaçador antes da tabela
            ft.Text("RECEBIVEIS Agrupados", size=20, weight=ft.FontWeight.BOLD),
            ft.Container(height=10),
            recebiveis_data_table, # <--- ADICIONA A TABELA AQUI
            ft.Container(height=20), # Espaçador no final (opcional) 
             
            ],
            horizontal_alignment=ft.CrossAxisAlignment.START,
            expand=True 
        ), 
    ),
   

if __name__ == "__main__":
   # await ft.app_async(target=main)
    ft.app(target=main) # Forma recomendada de iniciar o Flet. Sem asyncio.run()