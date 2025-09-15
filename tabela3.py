# -*- coding: utf-8 -*-
# VERSÃO FINAL CORRIGIDA - Robusta para Cronotipo
# Instruções:
# 1. Salve este código como analisador_final.py
# 2. Instale as dependências: pip install openpyxl pandas
# 3. Execute no terminal: python analisador_final.py <caminho_para_sua_planilha.xlsx>

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import sys

# Verificação de dependências
try:
    import pandas
    import openpyxl
    print(f"✅ Pandas {pandas.__version__} e OpenPyXL {openpyxl.__version__} carregados com sucesso!")
except ImportError:
    print("❌ Erro: Execute 'pip install openpyxl pandas' no seu ambiente virtual")
    exit(1)

def encontrar_linha_cabecalho(caminho_arquivo):
    """Encontra o número da linha (base 0) onde o cabeçalho da tabela principal está localizado."""
    try:
        df_temp = pd.read_excel(caminho_arquivo, header=None)
        for i, row in df_temp.iterrows():
            valores_linha = [str(valor).strip() for valor in row.values]
            if 'EXAME' in valores_linha and 'CARACTERÍSTICA' in valores_linha:
                return i
    except Exception:
        return None
    return None

def processar_planilha_comparativo(caminho_arquivo_entrada):
    """
    Lê a planilha e aplica as regras de forma mais robusta, garantindo que o cronotipo seja processado.
    """
    indice_cabecalho = encontrar_linha_cabecalho(caminho_arquivo_entrada)
    if indice_cabecalho is None:
        print("❌ Erro: Não foi possível encontrar a linha de cabeçalho com 'EXAME' e 'CARACTERÍSTICA'.")
        return None

    try:
        df = pd.read_excel(caminho_arquivo_entrada, header=indice_cabecalho)
        print(f"📖 Planilha '{caminho_arquivo_entrada}' lida com sucesso, usando a linha {indice_cabecalho + 1}.")
    except Exception as e:
        print(f"❌ Erro ao ler o arquivo Excel: {e}")
        return None

    df.columns = df.columns.str.strip()
    dados_processados = []
    df_innata = df[df['EXAME'] == 'Innata'].copy()

    for index, row in df_innata.iterrows():
        # Converte para string para evitar erros com células vazias (NaN)
        caracteristica = str(row['CARACTERÍSTICA'])
        resultado_c = str(row['POSSIBILIDADE 1'])
        
        # Limpa o texto 'nan' que pode aparecer de células vazias
        if resultado_c.lower() == 'nan':
            resultado_c = ""

        nova_linha = [caracteristica, "", ""]
        caracteristica_lower = caracteristica.lower()
        resultado_lower = resultado_c.lower()

        # --- LÓGICA CORRIGIDA E MAIS ROBUSTA ---

        # 1. Trata o CRONOTIPO primeiro
        if "cronotipo" in caracteristica_lower:
            # Verifica se o resultado contém alguma das palavras-chave esperadas
            if any(kw in resultado_lower for kw in ["diurno", "intermediaria", "vespertino"]):
                nova_linha[1] = resultado_c
        
        # 2. Se não for cronotipo, aplica as outras regras
        elif "comum" in resultado_lower:
            nova_linha[1] = resultado_c
        elif "maior" in resultado_lower:
            nova_linha[2] = resultado_c
        
        dados_processados.append(nova_linha)
    return dados_processados

def criar_tabela_excel_final(dados_tabela):
    """
    Cria a planilha Excel de saída com formatação e a regra de mesclagem para o cronotipo.
    """
    df = pd.DataFrame(dados_tabela, columns=['CARACTERÍSTICA', 'Resultado Favorável / Cronotipo', 'Resultado de Atenção'])
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    nome_arquivo_saida = f'tabela_genetica_resumo_final_{timestamp}.xlsx'

    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = "Análise Genética Resumo"

    # --- Estilos ---
    font_header = Font(bold=True, color="FFFFFF", size=12)
    font_body = Font(size=11)
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    fill_header = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    fill_b = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid") # Verde
    fill_c = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid") # Rosa/Laranja
    fill_cronotipo = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid") # Cinza
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    # --- Cabeçalho ---
    headers = ['CARACTERÍSTICA', 'Probabilidade Comum (Resultado Favorável)', 'Probabilidade Maior (Resultado de Atenção)']
    for col_num, header_title in enumerate(headers, 1):
        cell = worksheet.cell(row=1, column=col_num, value=header_title)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = thin_border

    # --- Dados ---
    for row_num, row_data in enumerate(df.values, 2):
        caracteristica_atual = row_data[0]
        
        # Lógica de formatação especial para a linha do CRONOTIPO
        if "cronotipo" in str(caracteristica_atual).lower():
            worksheet.merge_cells(start_row=row_num, start_column=2, end_row=row_num, end_column=3)
            cell_a = worksheet.cell(row=row_num, column=1, value=caracteristica_atual)
            cell_a.alignment = align_left; cell_a.font = font_body; cell_a.border = thin_border
            
            valor_cronotipo = row_data[1]
            cell_merged = worksheet.cell(row=row_num, column=2, value=valor_cronotipo)
            cell_merged.alignment = align_center; cell_merged.font = font_body; cell_merged.fill = fill_cronotipo; cell_merged.border = thin_border
            
            worksheet.cell(row=row_num, column=3).border = thin_border
        else:
            # Lógica normal para as outras linhas
            for col_num, cell_value in enumerate(row_data, 1):
                cell = worksheet.cell(row=row_num, column=col_num, value=cell_value)
                cell.font = font_body; cell.border = thin_border
                if col_num == 1:
                    cell.alignment = align_left
                else:
                    cell.alignment = align_center
                    if cell_value and str(cell_value).strip() != "":
                        if col_num == 2: cell.fill = fill_b
                        elif col_num == 3: cell.fill = fill_c
    
    # --- Ajustes Finais ---
    worksheet.column_dimensions[get_column_letter(1)].width = 50
    worksheet.column_dimensions[get_column_letter(2)].width = 30
    worksheet.column_dimensions[get_column_letter(3)].width = 30
    worksheet.row_dimensions[1].height = 30

    workbook.save(nome_arquivo_saida)
    print(f"\n✅ Planilha de resumo criada com sucesso: '{nome_arquivo_saida}'")

def main():
    if len(sys.argv) < 2:
        print("❌ Erro: Forneça o caminho da planilha Excel como argumento."); print("   Uso: python analisador_final.py <arquivo.xlsx>"); sys.exit(1)
        
    caminho_arquivo_entrada = sys.argv[1]
    print("Iniciando processamento da tabela genética...")
    dados_processados = processar_planilha_comparativo(caminho_arquivo_entrada)
    
    if dados_processados:
        criar_tabela_excel_final(dados_processados)
        print("\n🎉 Processamento concluído com sucesso!")
    else:
        print("\n⚠️ Nenhum dado foi processado. Verifique a planilha de entrada.")

if __name__ == "__main__":
    main()
