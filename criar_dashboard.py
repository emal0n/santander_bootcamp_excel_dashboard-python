#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para criar dashboard de vendas no Excel
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

def criar_dashboard():
    """Cria dashboard completo de vendas"""
    
    # Ler dados
    print("Lendo dados...")
    df = pd.read_excel('base.xlsx', sheet_name=1)  # Sheet Bases
    
    # Criar workbook
    wb = Workbook()
    
    # Remover sheet padrão
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # ========== SHEET: DADOS ==========
    ws_dados = wb.create_sheet("Dados", 0)
    
    # Escrever cabeçalhos
    headers = df.columns.tolist()
    for col_num, header in enumerate(headers, 1):
        cell = ws_dados.cell(row=1, column=col_num)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Escrever dados
    for row_num, row_data in enumerate(df.values, 2):
        for col_num, value in enumerate(row_data, 1):
            cell = ws_dados.cell(row=row_num, column=col_num)
            cell.value = value
            if isinstance(value, (int, float)) and col_num > 4:  # Valores numéricos
                cell.number_format = '#,##0.00'
    
    # Ajustar largura das colunas
    for col_num in range(1, len(headers) + 1):
        ws_dados.column_dimensions[get_column_letter(col_num)].width = 15
    
    # ========== SHEET: RESUMO ==========
    ws_resumo = wb.create_sheet("Resumo", 1)
    
    # Título
    ws_resumo['A1'] = "RESUMO DE VENDAS"
    ws_resumo['A1'].font = Font(size=18, bold=True, color="FFFFFF")
    ws_resumo['A1'].fill = PatternFill(start_color="9BC848", end_color="9BC848", fill_type="solid")
    ws_resumo.merge_cells('A1:D1')
    ws_resumo['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    # Métricas principais
    receita_total = df['Total Value'].sum()
    receita_media = df['Total Value'].mean()
    total_assinantes = len(df)
    
    metricas = [
        ["Métrica", "Valor"],
        ["Total de Assinantes", total_assinantes],
        ["Receita Total", f"R$ {receita_total:,.2f}"],
        ["Receita Média por Assinante", f"R$ {receita_media:,.2f}"],
        ["", ""],
        ["Por Plano", ""],
    ]
    
    row = 3
    for metrica, valor in metricas:
        ws_resumo.cell(row=row, column=1).value = metrica
        ws_resumo.cell(row=row, column=2).value = valor
        if row > 1:
            ws_resumo.cell(row=row, column=1).font = Font(bold=True)
        row += 1
    
    # Resumo por Plano
    resumo_plano = df.groupby('Plan').agg({
        'Total Value': ['sum', 'mean', 'count']
    }).round(2)
    resumo_plano.columns = ['Receita Total', 'Receita Média', 'Quantidade']
    resumo_plano = resumo_plano.reset_index()
    
    # Cabeçalhos
    ws_resumo.cell(row=row, column=1).value = "Plano"
    ws_resumo.cell(row=row, column=2).value = "Receita Total"
    ws_resumo.cell(row=row, column=3).value = "Receita Média"
    ws_resumo.cell(row=row, column=4).value = "Quantidade"
    for col in range(1, 5):
        cell = ws_resumo.cell(row=row, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="22C55E", end_color="22C55E", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    row += 1
    
    # Dados por plano
    for _, linha in resumo_plano.iterrows():
        ws_resumo.cell(row=row, column=1).value = linha['Plan']
        ws_resumo.cell(row=row, column=2).value = linha['Receita Total']
        ws_resumo.cell(row=row, column=2).number_format = '#,##0.00'
        ws_resumo.cell(row=row, column=3).value = linha['Receita Média']
        ws_resumo.cell(row=row, column=3).number_format = '#,##0.00'
        ws_resumo.cell(row=row, column=4).value = linha['Quantidade']
        row += 1
    
    # Resumo por Tipo de Assinatura
    row += 2
    ws_resumo.cell(row=row, column=1).value = "Por Tipo de Assinatura"
    ws_resumo.cell(row=row, column=1).font = Font(bold=True, size=12)
    row += 1
    
    resumo_tipo = df.groupby('Subscription Type').agg({
        'Total Value': ['sum', 'mean', 'count']
    }).round(2)
    resumo_tipo.columns = ['Receita Total', 'Receita Média', 'Quantidade']
    resumo_tipo = resumo_tipo.reset_index()
    
    # Cabeçalhos
    ws_resumo.cell(row=row, column=1).value = "Tipo"
    ws_resumo.cell(row=row, column=2).value = "Receita Total"
    ws_resumo.cell(row=row, column=3).value = "Receita Média"
    ws_resumo.cell(row=row, column=4).value = "Quantidade"
    for col in range(1, 5):
        cell = ws_resumo.cell(row=row, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="2AE6B1", end_color="2AE6B1", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    row += 1
    
    # Dados por tipo
    for _, linha in resumo_tipo.iterrows():
        ws_resumo.cell(row=row, column=1).value = linha['Subscription Type']
        ws_resumo.cell(row=row, column=2).value = linha['Receita Total']
        ws_resumo.cell(row=row, column=2).number_format = '#,##0.00'
        ws_resumo.cell(row=row, column=3).value = linha['Receita Média']
        ws_resumo.cell(row=row, column=3).number_format = '#,##0.00'
        ws_resumo.cell(row=row, column=4).value = linha['Quantidade']
        row += 1
    
    # Ajustar largura das colunas
    ws_resumo.column_dimensions['A'].width = 25
    ws_resumo.column_dimensions['B'].width = 20
    ws_resumo.column_dimensions['C'].width = 20
    ws_resumo.column_dimensions['D'].width = 15
    
    # ========== SHEET: DASHBOARD ==========
    ws_dashboard = wb.create_sheet("Dashboard", 2)
    
    # Título principal
    ws_dashboard['A1'] = "DASHBOARD DE VENDAS - XBOX"
    ws_dashboard['A1'].font = Font(size=20, bold=True, color="FFFFFF")
    ws_dashboard['A1'].fill = PatternFill(start_color="9BC848", end_color="9BC848", fill_type="solid")
    ws_dashboard.merge_cells('A1:F1')
    ws_dashboard['A1'].alignment = Alignment(horizontal="center", vertical="center")
    ws_dashboard.row_dimensions[1].height = 30
    
    # Cards de métricas principais
    row = 3
    
    # Card 1: Total de Assinantes
    ws_dashboard.cell(row=row, column=1).value = "Total de Assinantes"
    ws_dashboard.cell(row=row, column=1).font = Font(bold=True, size=11)
    ws_dashboard.cell(row=row+1, column=1).value = total_assinantes
    ws_dashboard.cell(row=row+1, column=1).font = Font(size=24, bold=True, color="FFFFFF")
    ws_dashboard.cell(row=row+1, column=1).fill = PatternFill(start_color="22C55E", end_color="22C55E", fill_type="solid")
    ws_dashboard.cell(row=row+1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws_dashboard.merge_cells(f'A{row+1}:B{row+1}')
    ws_dashboard.row_dimensions[row+1].height = 40
    
    # Card 2: Receita Total
    ws_dashboard.cell(row=row, column=3).value = "Receita Total"
    ws_dashboard.cell(row=row, column=3).font = Font(bold=True, size=11)
    ws_dashboard.cell(row=row+1, column=3).value = f"R$ {receita_total:,.2f}"
    ws_dashboard.cell(row=row+1, column=3).font = Font(size=20, bold=True, color="FFFFFF")
    ws_dashboard.cell(row=row+1, column=3).fill = PatternFill(start_color="9BC848", end_color="9BC848", fill_type="solid")
    ws_dashboard.cell(row=row+1, column=3).alignment = Alignment(horizontal="center", vertical="center")
    ws_dashboard.merge_cells(f'C{row+1}:D{row+1}')
    ws_dashboard.row_dimensions[row+1].height = 40
    
    # Card 3: Receita Média
    ws_dashboard.cell(row=row, column=5).value = "Receita Média"
    ws_dashboard.cell(row=row, column=5).font = Font(bold=True, size=11)
    ws_dashboard.cell(row=row+1, column=5).value = f"R$ {receita_media:,.2f}"
    ws_dashboard.cell(row=row+1, column=5).font = Font(size=20, bold=True, color="FFFFFF")
    ws_dashboard.cell(row=row+1, column=5).fill = PatternFill(start_color="2AE6B1", end_color="2AE6B1", fill_type="solid")
    ws_dashboard.cell(row=row+1, column=5).alignment = Alignment(horizontal="center", vertical="center")
    ws_dashboard.merge_cells(f'E{row+1}:F{row+1}')
    ws_dashboard.row_dimensions[row+1].height = 40
    
    # Tabela: Receita por Plano
    row = 8
    ws_dashboard.cell(row=row, column=1).value = "Receita por Plano"
    ws_dashboard.cell(row=row, column=1).font = Font(bold=True, size=14)
    row += 1
    
    # Cabeçalhos
    ws_dashboard.cell(row=row, column=1).value = "Plano"
    ws_dashboard.cell(row=row, column=2).value = "Receita Total"
    ws_dashboard.cell(row=row, column=3).value = "Quantidade"
    ws_dashboard.cell(row=row, column=4).value = "% do Total"
    
    for col in range(1, 5):
        cell = ws_dashboard.cell(row=row, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    row += 1
    
    # Dados
    for _, linha in resumo_plano.iterrows():
        ws_dashboard.cell(row=row, column=1).value = linha['Plan']
        ws_dashboard.cell(row=row, column=2).value = linha['Receita Total']
        ws_dashboard.cell(row=row, column=2).number_format = '#,##0.00'
        ws_dashboard.cell(row=row, column=3).value = int(linha['Quantidade'])
        percentual = (linha['Receita Total'] / receita_total) * 100
        ws_dashboard.cell(row=row, column=4).value = f"{percentual:.1f}%"
        row += 1
    
    # Tabela: Receita por Tipo de Assinatura
    row += 2
    ws_dashboard.cell(row=row, column=1).value = "Receita por Tipo de Assinatura"
    ws_dashboard.cell(row=row, column=1).font = Font(bold=True, size=14)
    row += 1
    
    # Cabeçalhos
    ws_dashboard.cell(row=row, column=1).value = "Tipo"
    ws_dashboard.cell(row=row, column=2).value = "Receita Total"
    ws_dashboard.cell(row=row, column=3).value = "Quantidade"
    ws_dashboard.cell(row=row, column=4).value = "% do Total"
    
    for col in range(1, 5):
        cell = ws_dashboard.cell(row=row, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    row += 1
    
    # Dados
    for _, linha in resumo_tipo.iterrows():
        ws_dashboard.cell(row=row, column=1).value = linha['Subscription Type']
        ws_dashboard.cell(row=row, column=2).value = linha['Receita Total']
        ws_dashboard.cell(row=row, column=2).number_format = '#,##0.00'
        ws_dashboard.cell(row=row, column=3).value = int(linha['Quantidade'])
        percentual = (linha['Receita Total'] / receita_total) * 100
        ws_dashboard.cell(row=row, column=4).value = f"{percentual:.1f}%"
        row += 1
    
    # Estatísticas adicionais
    row += 2
    ws_dashboard.cell(row=row, column=1).value = "Estatísticas Adicionais"
    ws_dashboard.cell(row=row, column=1).font = Font(bold=True, size=14)
    row += 1
    
    # Renovação automática
    auto_renewal = df['Auto Renewal'].value_counts()
    ws_dashboard.cell(row=row, column=1).value = "Renovação Automática"
    ws_dashboard.cell(row=row, column=1).font = Font(bold=True)
    row += 1
    for status, count in auto_renewal.items():
        ws_dashboard.cell(row=row, column=1).value = status
        ws_dashboard.cell(row=row, column=2).value = count
        row += 1
    
    # Season Passes
    row += 1
    ws_dashboard.cell(row=row, column=1).value = "Season Passes"
    ws_dashboard.cell(row=row, column=1).font = Font(bold=True)
    row += 1
    ea_play = df[df['EA Play Season Pass'] == 'Yes'].shape[0]
    minecraft = df[df['Minecraft Season Pass'] == 'Yes'].shape[0]
    ws_dashboard.cell(row=row, column=1).value = "EA Play"
    ws_dashboard.cell(row=row, column=2).value = ea_play
    row += 1
    ws_dashboard.cell(row=row, column=1).value = "Minecraft"
    ws_dashboard.cell(row=row, column=2).value = minecraft
    
    # Ajustar largura das colunas
    ws_dashboard.column_dimensions['A'].width = 25
    ws_dashboard.column_dimensions['B'].width = 18
    ws_dashboard.column_dimensions['C'].width = 15
    ws_dashboard.column_dimensions['D'].width = 15
    ws_dashboard.column_dimensions['E'].width = 18
    ws_dashboard.column_dimensions['F'].width = 18
    
    # ========== SHEET: ANÁLISES ==========
    ws_analises = wb.create_sheet("Análises", 3)
    
    # Análise temporal (se houver datas)
    if 'Start Date' in df.columns:
        df['Start Date'] = pd.to_datetime(df['Start Date'])
        df['Mês'] = df['Start Date'].dt.to_period('M')
        receita_mensal = df.groupby('Mês')['Total Value'].sum().reset_index()
        receita_mensal['Mês'] = receita_mensal['Mês'].astype(str)
        
        ws_analises['A1'] = "Receita Mensal"
        ws_analises['A1'].font = Font(bold=True, size=14)
        
        # Cabeçalhos
        ws_analises.cell(row=2, column=1).value = "Mês"
        ws_analises.cell(row=2, column=2).value = "Receita Total"
        for col in range(1, 3):
            cell = ws_analises.cell(row=2, column=col)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        
        # Dados
        for idx, linha in receita_mensal.iterrows():
            ws_analises.cell(row=idx+3, column=1).value = linha['Mês']
            ws_analises.cell(row=idx+3, column=2).value = linha['Total Value']
            ws_analises.cell(row=idx+3, column=2).number_format = '#,##0.00'
        
        ws_analises.column_dimensions['A'].width = 15
        ws_analises.column_dimensions['B'].width = 18
    
    # Salvar arquivo
    print("Salvando dashboard...")
    wb.save('dashboard_vendas.xlsx')
    print("Dashboard criado com sucesso: dashboard_vendas.xlsx")

if __name__ == "__main__":
    criar_dashboard()

