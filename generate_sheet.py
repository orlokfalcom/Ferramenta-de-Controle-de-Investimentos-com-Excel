import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule

def create_fii_simulator_premium():
    wb = openpyxl.Workbook()
    
    # ----------------------------------------------------
    # STYLES DEFINITION
    # ----------------------------------------------------
    # Fonts
    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_section = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11)
    font_italic = Font(name="Calibri", size=10, italic=True)
    
    # Card Fonts
    font_card_title = Font(name="Calibri", size=9, bold=True, color="595959")
    font_card_value_navy = Font(name="Calibri", size=15, bold=True, color="1B365D")
    font_card_value_green = Font(name="Calibri", size=15, bold=True, color="00A86B")
    
    # Fills
    fill_navy = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    fill_navy_light = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
    fill_green_light = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
    fill_accent_header = PatternFill(start_color="2C4D75", end_color="2C4D75", fill_type="solid")
    fill_zebra = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    # Borders
    thin_side = Side(border_style="thin", color="D9D9D9")
    border_thin = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # Alignments
    align_center = Alignment(horizontal="center", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    align_wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # ----------------------------------------------------
    # SHEET 1: SIMULADOR DINÂMICO
    # ----------------------------------------------------
    ws1 = wb.active
    ws1.title = "Simulador Dinâmico"
    ws1.sheet_view.showGridLines = True
    
    # Set column widths for a wider compared layout
    col_widths = {
        'A': 2,    # Spacer
        'B': 32,   # Parâmetro Label
        'C': 16,   # Parâmetro Valor
        'D': 3,    # Spacer
        'E': 8,    # Mês
        'F': 15,   # Preço Cota
        'G': 18,   # Cotas Iniciais (Com Reinv)
        'H': 15,   # Aporte Mensal
        'I': 15,   # Cotas Aporte
        'J': 20,   # Rendimentos (R$)
        'K': 18,   # Cotas Reinvestidas
        'L': 18,   # Total Cotas (Com Reinv)
        'M': 23,   # Patrimônio (Com Reinv)
        'N': 18,   # Total Cotas (Sem Reinv)
        'O': 23,   # Patrimônio (Sem Reinv)
        'P': 22,   # Dividendos Acumulados
        'Q': 20,   # Total Investido
        'R': 20    # Spacer/Card 5 helper width
    }
    for col, width in col_widths.items():
        ws1.column_dimensions[col].width = width

    # Title Block
    ws1.merge_cells("B2:C2")
    ws1["B2"] = "PARÂMETROS DE SIMULAÇÃO"
    ws1["B2"].font = font_section
    ws1["B2"].fill = fill_navy
    ws1["B2"].alignment = align_center
    
    # Inputs list (label, default value, format)
    inputs = [
        ("Aporte Inicial (R$)", 10000.00, '"R$ "#,##0.00'),
        ("Aporte Mensal (R$)", 500.00, '"R$ "#,##0.00'),
        ("Rendimento Mensal (%)", 0.008, '0.00%'),
        ("Preço Médio da Cota (R$)", 100.00, '"R$ "#,##0.00'),
        ("Valorização da Cota (% a.m.)", 0.002, '0.00%'),
        ("Período da Simulação (Meses)", 120, '#,##0'),
        ("Reinvestir Dividendos?", "Sim", None)
    ]
    
    for idx, (label, val, fmt) in enumerate(inputs, start=3):
        cell_lbl = ws1.cell(row=idx, column=2, value=label)
        cell_val = ws1.cell(row=idx, column=3, value=val)
        
        cell_lbl.font = font_bold
        cell_lbl.border = border_thin
        cell_lbl.fill = fill_zebra
        
        cell_val.font = font_regular
        cell_val.border = border_thin
        cell_val.alignment = align_center
        if fmt:
            cell_val.number_format = fmt
            
    # Add Data Validation for C9 (Reinvestir)
    dv = DataValidation(type="list", formula1='"Sim,Não"', allow_blank=True)
    ws1.add_data_validation(dv)
    dv.add(ws1["C9"])

    # ----------------------------------------------------
    # SUMMARY CARDS (KPIs) - 5 Symmetric Cards
    # ----------------------------------------------------
    # We place the cards on rows 3-5, spanning columns E to R
    cards = [
        ("E3", "F5", "TOTAL INVESTIDO", "=INDEX(Q13:Q252, $C$8)", "navy"),
        ("H3", "I5", "PATR. C/ REINVEST.", "=INDEX(M13:M252, $C$8)", "navy"),
        ("K3", "L5", "PATR. S/ REINVEST.", "=INDEX(O13:O252, $C$8)", "navy"),
        ("N3", "O5", "DIFERENÇA (BOLA DE NEVE)", "=H4-K4", "green"),
        ("Q3", "R5", "RENDA MENSAL FINAL", "=INDEX(J13:J252, $C$8)", "green")
    ]
    
    for min_cell, max_cell, label, formula, theme in cards:
        min_row, min_col = openpyxl.utils.coordinate_to_tuple(min_cell)
        max_row, max_col = openpyxl.utils.coordinate_to_tuple(max_cell)
        
        # Merge title row (row 3)
        ws1.merge_cells(start_row=min_row, start_column=min_col, end_row=min_row, end_column=max_col)
        title_cell = ws1.cell(row=min_row, column=min_col, value=label)
        title_cell.font = font_card_title
        title_cell.alignment = align_center
        title_cell.fill = fill_navy_light if theme == "navy" else fill_green_light
        
        # Merge value rows (rows 4 and 5)
        ws1.merge_cells(start_row=min_row+1, start_column=min_col, end_row=max_row, end_column=max_col)
        val_cell = ws1.cell(row=min_row+1, column=min_col, value=formula)
        val_cell.font = font_card_value_navy if theme == "navy" else font_card_value_green
        val_cell.alignment = align_center
        val_cell.number_format = '"R$ "#,##0.00'
        
        # Apply borders and backgrounds
        for r in range(min_row, max_row+1):
            for c in range(min_col, max_col+1):
                cell = ws1.cell(row=r, column=c)
                cell.border = border_thin
                if r > min_row:
                    cell.fill = fill_white

    # ----------------------------------------------------
    # PROJECTION TABLE HEADERS (Row 11)
    # ----------------------------------------------------
    headers = [
        "Mês", "Preço Cota", "Cotas Iniciais", "Aporte Mês", 
        "Cotas Aporte", "Rendimentos (R$)", "Cotas Reinvest.", 
        "Total Cotas C/R", "Patrimônio C/R", "Total Cotas S/R",
        "Patrimônio S/R", "Rendimentos Acum.", "Total Investido"
    ]
    
    for idx, header in enumerate(headers, start=5):
        cell = ws1.cell(row=11, column=idx, value=header)
        cell.font = font_section
        cell.fill = fill_navy
        cell.alignment = align_center
        cell.border = border_thin
        
    # ----------------------------------------------------
    # ROW 12: Month 0 (Starting point)
    # ----------------------------------------------------
    ws1.cell(row=12, column=5, value=0).alignment = align_center
    ws1.cell(row=12, column=6, value="=C6").number_format = '"R$ "#,##0.00'
    ws1.cell(row=12, column=7, value=0).number_format = '#,##0.00'
    ws1.cell(row=12, column=8, value=0).number_format = '"R$ "#,##0.00'
    ws1.cell(row=12, column=9, value=0).number_format = '#,##0.00'
    ws1.cell(row=12, column=10, value=0).number_format = '"R$ "#,##0.00'
    ws1.cell(row=12, column=11, value=0).number_format = '#,##0.00'
    ws1.cell(row=12, column=12, value="=C3/F12").number_format = '#,##0.00'      # Total Cotas C/R
    ws1.cell(row=12, column=13, value="=L12*F12").number_format = '"R$ "#,##0.00'    # Patr C/R
    ws1.cell(row=12, column=14, value="=C3/F12").number_format = '#,##0.00'      # Total Cotas S/R
    ws1.cell(row=12, column=15, value="=N12*F12").number_format = '"R$ "#,##0.00'    # Patr S/R
    ws1.cell(row=12, column=16, value=0).number_format = '"R$ "#,##0.00'
    ws1.cell(row=12, column=17, value="=C3").number_format = '"R$ "#,##0.00'
    
    # Style row 12
    for c in range(5, 18):
        cell = ws1.cell(row=12, column=c)
        cell.font = font_bold
        cell.border = border_thin
        cell.fill = fill_navy_light
        if c > 5:
            cell.alignment = align_right

    # ----------------------------------------------------
    # ROWS 13 to 252 (Months 1 to 240)
    # ----------------------------------------------------
    for r in range(13, 253):
        m = r - 12
        
        # Mês
        ws1.cell(row=r, column=5, value=m).alignment = align_center
        # Preço Cota
        ws1.cell(row=r, column=6, value=f"=F{r-1}*(1+$C$7)").number_format = '"R$ "#,##0.00'
        # Cotas Iniciais
        ws1.cell(row=r, column=7, value=f"=L{r-1}").number_format = '#,##0.00'
        # Aporte Mês
        ws1.cell(row=r, column=8, value="=$C$4").number_format = '"R$ "#,##0.00'
        # Cotas Aporte
        ws1.cell(row=r, column=9, value=f"=H{r}/F{r}").number_format = '#,##0.00'
        # Rendimentos (R$)
        ws1.cell(row=r, column=10, value=f"=G{r}*(F{r}*$C$5)").number_format = '"R$ "#,##0.00'
        # Cotas Reinvestidas
        ws1.cell(row=r, column=11, value=f'=IF($C$9="Sim", J{r}/F{r}, 0)').number_format = '#,##0.00'
        # Total Cotas C/R
        ws1.cell(row=r, column=12, value=f"=G{r}+I{r}+K{r}").number_format = '#,##0.00'
        # Patrimônio C/R
        ws1.cell(row=r, column=13, value=f"=L{r}*F{r}").number_format = '"R$ "#,##0.00'
        # Total Cotas S/R: Cotas S/R anterior + Cotas de Aporte do mês
        ws1.cell(row=r, column=14, value=f"=N{r-1}+I{r}").number_format = '#,##0.00'
        # Patrimônio S/R: Total Cotas S/R * Preço Cota
        ws1.cell(row=r, column=15, value=f"=N{r}*F{r}").number_format = '"R$ "#,##0.00'
        # Rendimentos Acumulados
        ws1.cell(row=r, column=16, value=f"=P{r-1}+J{r}").number_format = '"R$ "#,##0.00'
        # Total Investido
        ws1.cell(row=r, column=17, value=f"=Q{r-1}+H{r}").number_format = '"R$ "#,##0.00'
        
        # Apply zebra patterns
        row_fill = fill_zebra if m % 2 == 0 else fill_white
        for c in range(5, 18):
            cell = ws1.cell(row=r, column=c)
            cell.font = font_regular
            cell.border = border_thin
            cell.fill = row_fill
            if c > 5:
                cell.alignment = align_right

    # ----------------------------------------------------
    # CONDITIONAL FORMATTING (MILESTONES)
    # ----------------------------------------------------
    # Magic Number Milestone (Column K >= 1.0)
    magic_fill = PatternFill(start_color="C8E6C9", end_color="C8E6C9", fill_type="solid") # Soft green
    magic_font = Font(color="1B5E20", bold=True)
    rule_magic = CellIsRule(operator='greaterThanOrEqual', formula=['1.0'], stopIfTrue=True, fill=magic_fill, font=magic_font)
    ws1.conditional_formatting.add("K13:K252", rule_magic)
    
    # Financial Independence Milestone (Rendimentos J >= Aporte H)
    indep_fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid") # Soft blue
    indep_font = Font(color="0D47A1", bold=True)
    rule_indep = FormulaRule(formula=['J13>=H13'], stopIfTrue=True, fill=indep_fill, font=indep_font)
    ws1.conditional_formatting.add("J13:J252", rule_indep)

    # ----------------------------------------------------
    # LINE CHART WITH THREE SERIES
    # ----------------------------------------------------
    chart = LineChart()
    chart.title = "Evolução Patrimonial: Com Reinvestimento vs Sem Reinvestimento vs Total Aportado"
    chart.style = 13
    chart.y_axis.title = "Valor Projetado (R$)"
    chart.x_axis.title = "Período (Meses)"
    
    xvalues = Reference(ws1, min_col=5, min_row=13, max_row=252) # Column E (Months)
    
    # Series:
    # 1. Column M: Patrimônio C/R (Index 13)
    # 2. Column O: Patrimônio S/R (Index 15)
    # 3. Column Q: Total Investido (Index 17)
    patr_ref = Reference(ws1, min_col=13, min_row=11, max_row=252)
    patr_sr_ref = Reference(ws1, min_col=15, min_row=11, max_row=252)
    inv_ref = Reference(ws1, min_col=17, min_row=11, max_row=252)
    
    chart.add_data(patr_ref, titles_from_data=True)
    chart.add_data(patr_sr_ref, titles_from_data=True)
    chart.add_data(inv_ref, titles_from_data=True)
    chart.set_categories(xvalues)
    
    chart.width = 18
    chart.height = 14
    
    # Apply elegant colors to lines
    try:
        # Series 1: Patrimônio C/R (Mint Green #00A86B)
        chart.series[0].graphicalProperties.line.solidFill = "00A86B"
        chart.series[0].graphicalProperties.line.width = 28000
        
        # Series 2: Patrimônio S/R (Orange/Yellow #FF9800)
        chart.series[1].graphicalProperties.line.solidFill = "FF9800"
        chart.series[1].graphicalProperties.line.width = 20000
        
        # Series 3: Total Investido (Gray #9E9E9E)
        chart.series[2].graphicalProperties.line.solidFill = "9E9E9E"
        chart.series[2].graphicalProperties.line.width = 15000
    except Exception as e:
        print("Nota sobre estilização do gráfico: ", e)
        
    ws1.add_chart(chart, "B12")

    # ----------------------------------------------------
    # SHEET 2: GUIA E CONCEITOS
    # ----------------------------------------------------
    ws2 = wb.create_sheet(title="Guia e Conceitos")
    ws2.sheet_view.showGridLines = True
    
    # Set widths
    ws2.column_dimensions['A'].width = 2
    ws2.column_dimensions['B'].width = 30
    ws2.column_dimensions['C'].width = 65
    ws2.column_dimensions['D'].width = 45
    
    # Title
    ws2.merge_cells("B2:D2")
    ws2["B2"] = "GUIA EXPLICATIVO - INVESTIMENTO EM FUNDOS IMOBILIÁRIOS"
    ws2["B2"].font = font_title
    ws2["B2"].fill = fill_navy
    ws2["B2"].alignment = align_center
    ws2.row_dimensions[2].height = 40
    
    # Header Row
    headers_guide = ["Termo / Conceito", "Significado e Importância", "Exemplo Prático / Simulação"]
    for idx, header in enumerate(headers_guide, start=2):
        cell = ws2.cell(row=4, column=idx, value=header)
        cell.font = font_section
        cell.fill = fill_accent_header
        cell.alignment = align_center
        cell.border = border_thin
    ws2.row_dimensions[4].height = 25
    
    # Glossary data
    glossary = [
        (
            "Fundo Imobiliário (FII)",
            "Veículo de investimento coletivo focado em ativos imobiliários. Permite que investidores de qualquer porte comprem fatias de grandes propriedades e recebam uma fatia proporcional dos aluguéis.",
            "Em vez de comprar um galpão logístico por R$ 20 milhões, você compra uma cota por R$ 100,00 e recebe o aluguel proporcional."
        ),
        (
            "Dividend Yield (DY)",
            "Porcentagem que indica a rentabilidade gerada através de dividendos/aluguéis em relação ao preço da cota. É o fluxo de caixa mensal livre que cai diretamente na sua conta.",
            "Se o FII custa R$ 100,00 e paga R$ 0,80 de dividendos por mês, o seu Dividend Yield é de 0,80% a.m."
        ),
        (
            "Aporte Mensal",
            "Aporte recorrente de novos recursos à carteira. A constância nos aportes acelera dramaticamente o efeito dos juros compostos nas fases iniciais do acúmulo de riqueza.",
            "Investir R$ 500,00 todo mês, além do montante inicial, garante a compra constante de novas cotas."
        ),
        (
            "Valorização de Cotas",
            "Crescimento do valor de mercado dos imóveis no tempo (geralmente indexados ao IPCA/IGPM). Reflete a inflação e a valorização real dos imóveis da carteira física do fundo.",
            "Um imóvel que se valoriza aumenta o valor patrimonial do fundo, elevando o preço da cota de R$ 100,00 para R$ 102,00 no ano."
        ),
        (
            "Número Mágico (Magic Number)",
            "Ponto de inflexão em que o rendimento gerado pela sua carteira de FIIs é suficiente para comprar uma cota adicional do mesmo fundo sem gastar novos recursos. É a bola de neve iniciando.",
            "Se a cota custa R$ 100,00 e paga R$ 0,80, você atinge o Número Mágico ao comprar 125 cotas. Os R$ 100,00 recebidos compram a 126ª cota sozinhos."
        ),
        (
            "Efeito Bola de Neve",
            "O ciclo virtuoso do reinvestimento: você recebe dividendos -> usa para comprar mais cotas -> no mês seguinte tem mais cotas -> recebe mais dividendos -> compra ainda mais cotas de forma acelerada.",
            "No início, a maior parte do crescimento vem do seu aporte. No longo prazo (10+ anos), o reinvestimento dos dividendos supera em muito o valor aportado por você."
        )
    ]
    
    for idx, (termo, significado, exemplo) in enumerate(glossary, start=5):
        ws2.row_dimensions[idx].height = 65
        
        c_termo = ws2.cell(row=idx, column=2, value=termo)
        c_termo.font = font_bold
        c_termo.fill = fill_zebra
        c_termo.border = border_thin
        c_termo.alignment = align_center
        
        c_sig = ws2.cell(row=idx, column=3, value=significado)
        c_sig.font = font_regular
        c_sig.border = border_thin
        c_sig.alignment = align_wrap
        
        c_ex = ws2.cell(row=idx, column=4, value=exemplo)
        c_ex.font = font_italic
        c_ex.border = border_thin
        c_ex.alignment = align_wrap
        c_ex.fill = fill_navy_light

    # ----------------------------------------------------
    # SAVE WORKBOOK
    # ----------------------------------------------------
    filename = "Simulador_Investimentos_FIIs.xlsx"
    wb.save(filename)
    print(f"Planilha Premium '{filename}' criada com sucesso!")

if __name__ == "__main__":
    create_fii_simulator_premium()
