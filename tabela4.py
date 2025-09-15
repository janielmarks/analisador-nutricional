# -*- coding: utf-8 -*-
# SOFTWARE 01
# Instruções:
# 1. Salve este código como analisador-sommos-tabela2_final.py
# 2. Instale as dependências: pip install openpyxl pandas
# 3. Execute no terminal: python analisador-sommos-tabela2_final.py <caminho_para_sua_planilha.xlsx>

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
    """
    Encontra o número da linha (base 0) onde o cabeçalho da tabela principal está localizado.
    Procura pela presença de 'EXAME' e 'CARACTERÍSTICA'.
    """
    try:
        df_temp = pd.read_excel(caminho_arquivo, header=None)
        for i, row in df_temp.iterrows():
            valores_linha = [str(valor).strip() for valor in row.values]
            if 'EXAME' in valores_linha and 'CARACTERÍSTICA' in valores_linha:
                return i
    except Exception:
        return None
    return None

def categorizar_caracteristica(caracteristica):
    """
    Categoriza as características em blocos: METABOLISMO, DIETA, EMAGRECIMENTO, SONO
    """
    caracteristica_lower = caracteristica.lower()
    
    # METABOLISMO
    if any(palavra in caracteristica_lower for palavra in [
        'tendência geral à obesidade', 'dificuldade em perder peso com dietas',
        'redução da taxa metabólica basal', 'redução do metabolismo dependente de leptina', 
        'dificuldade em ganhar massa muscular', 'redução na capacidade antioxidante'
    ]):
        return 'METABOLISMO'
    
    # DIETA
    elif any(palavra in caracteristica_lower for palavra in [
        'lentidão em sentir saciedade', 'redução na sensibilidade ao sabor doce',
        'redução na sensibilidade ao sabor/aspecto gorduroso', 'intolerância à lactose',
        'intolerância ao glúten'
    ]):
        return 'DIETA'
    
    # EMAGRECIMENTO
    elif any(palavra in caracteristica_lower for palavra in [
        'emagrecer em resposta ao exercício', 'emagrecer com dieta restrita em carboidratos',
        'emagrecer evitando carboidratos especificamente no turno da noite',
        'emagrecer com dieta rica em proteínas', 'emagrecer com dieta restrita em gorduras',
        'emagrecer com dieta do mediterrâneo', 'emagrecer com dieta de restrição calórica'
    ]):
        return 'EMAGRECIMENTO'
    
    # SONO
    elif 'cronótipo' in caracteristica_lower:
        return 'SONO'
    
    # Default caso não encontre categoria
    else:
        return 'OUTROS'

def ordenar_caracteristicas_por_bloco(caracteristicas_bloco, bloco):
    """
    Ordena as características dentro de cada bloco conforme a sequência especificada
    """
    if bloco == 'METABOLISMO':
        ordem = [
            'tendência geral à obesidade',
            'dificuldade em perder peso com dietas',
            'redução da taxa metabólica basal',
            'redução do metabolismo dependente de leptina',
            'dificuldade em ganhar massa muscular ao praticar exercício',
            'redução na capacidade antioxidante'
        ]
    elif bloco == 'DIETA':
        ordem = [
            'lentidão em sentir saciedade após as refeições',
            'redução na sensibilidade ao sabor doce da comida',
            'redução na sensibilidade ao sabor/aspecto gorduroso da comida',
            'intolerância à lactose',
            'intolerância ao glúten'
        ]
    elif bloco == 'EMAGRECIMENTO':
        ordem = [
            'emagrecer em resposta ao exercício',
            'emagrecer com dieta restrita em carboidratos',
            'emagrecer evitando carboidratos especificamente no turno da noite',
            'emagrecer com dieta rica em proteínas',
            'emagrecer com dieta restrita em gorduras (low fat)',
            'emagrecer com dieta do mediterrâneo',
            'emagrecer com dieta de restrição calórica'
        ]
    elif bloco == 'SONO':
        ordem = ['cronótipo']
    else:
        return caracteristicas_bloco
    
    # Ordena baseado na posição na lista de ordem
    def get_order_index(caracteristica):
        caracteristica_lower = caracteristica[0].lower()
        for i, item_ordem in enumerate(ordem):
            if item_ordem in caracteristica_lower:
                return i
        return 999  # Se não encontrar, coloca no final
    
    return sorted(caracteristicas_bloco, key=get_order_index)

def processar_planilha_comparativo(caminho_arquivo_entrada):
    """
    Lê a planilha de comparativo e aplica a lógica de preenchimento
    baseado SOMENTE na coluna 'POSSIBILIDADE 1', organizando por blocos.
    """
    indice_cabecalho = encontrar_linha_cabecalho(caminho_arquivo_entrada)

    if indice_cabecalho is None:
        print("❌ Erro: Não foi possível encontrar a linha de cabeçalho com 'EXAME' e 'CARACTERÍSTICA' na planilha.")
        return None

    try:
        df = pd.read_excel(caminho_arquivo_entrada, header=indice_cabecalho)
        print(f"📖 Planilha '{caminho_arquivo_entrada}' lida com sucesso, usando a linha {indice_cabecalho + 1} como cabeçalho.")
    except FileNotFoundError:
        print(f"❌ Erro: Arquivo de entrada não encontrado em '{caminho_arquivo_entrada}'")
        return None
    except Exception as e:
        print(f"❌ Erro ao ler o arquivo Excel: {e}")
        return None

    df.columns = df.columns.str.strip()
    colunas_esperadas = ['EXAME', 'CARACTERÍSTICA', 'POSSIBILIDADE 1']
    if not all(coluna in df.columns for coluna in colunas_esperadas):
        print(f"❌ Erro: O cabeçalho da planilha deve conter pelo menos as colunas: {colunas_esperadas}")
        print(f"   Colunas encontradas: {list(df.columns)}")
        return None

    # Dicionário para organizar por categoria
    dados_por_categoria = {
        'METABOLISMO': [],
        'DIETA': [],
        'EMAGRECIMENTO': [],
        'SONO': [],
        'OUTROS': []
    }
    
    df_innata = df[df['EXAME'] == 'Innata'].copy()

    for index, row in df_innata.iterrows():
        caracteristica = row['CARACTERÍSTICA']
        # Pega o valor SOMENTE da coluna 'POSSIBILIDADE 1' (Coluna C da tabela original)
        resultado_c = row['POSSIBILIDADE 1']
        
        # Categoriza a característica
        categoria = categorizar_caracteristica(caracteristica)

        nova_linha = [caracteristica, "", ""]

        # Aplica a lógica estritamente baseada no valor da 'POSSIBILIDADE 1'
        if isinstance(resultado_c, str):
            if "comum" in resultado_c.lower():
                # Se encontrar "comum", preenche a coluna B da nova tabela
                nova_linha[1] = resultado_c
            elif "maior" in resultado_c.lower():
                # Se encontrar "maior", preenche a coluna C da nova tabela
                nova_linha[2] = resultado_c
        
        # Adiciona à categoria correspondente
        dados_por_categoria[categoria].append(nova_linha)

    # Reorganiza os dados com os blocos na ordem correta
    dados_processados = []
    
    # Define a ordem dos blocos
    ordem_blocos = ['METABOLISMO', 'DIETA', 'EMAGRECIMENTO', 'SONO', 'OUTROS']
    
    for bloco in ordem_blocos:
        if dados_por_categoria[bloco]:  # Só adiciona se houver dados no bloco
            # Ordena as características dentro do bloco
            dados_por_categoria[bloco] = ordenar_caracteristicas_por_bloco(dados_por_categoria[bloco], bloco)
            
            # Adiciona linha de cabeçalho do bloco
            dados_processados.append([bloco, "", ""])
            # Adiciona as características do bloco
            dados_processados.extend(dados_por_categoria[bloco])

    return dados_processados

def criar_tabela_excel_final(dados_tabela):
    """
    Cria e formata a planilha Excel de saída com os dados processados organizados por blocos.
    """
    df = pd.DataFrame(dados_tabela, columns=['CARACTERÍSTICA', 'Probabilidade Comum', 'Probabilidade Maior'])
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    nome_arquivo_saida = f'tabela_genetica_resumo_{timestamp}.xlsx'

    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = "Análise Genética Resumo"

    font_header = Font(bold=True, color="FFFFFF", size=12)
    font_body = Font(size=11)
    font_bloco = Font(bold=True, color="FFFFFF", size=12)  # Fonte para cabeçalhos dos blocos
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)
    fill_header = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    fill_bloco = PatternFill(start_color="366092", end_color="366092", fill_type="solid")  # Azul mais escuro para blocos
    fill_b = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid") # Verde
    fill_c = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid") # Rosa/Laranja
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    headers = list(df.columns)
    for col_num, header_title in enumerate(headers, 1):
        cell = worksheet.cell(row=1, column=col_num, value=header_title)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = thin_border

    # Lista de blocos para identificar linhas de cabeçalho
    blocos = ['METABOLISMO', 'DIETA', 'EMAGRECIMENTO', 'SONO', 'OUTROS']

    for row_num, row_data in enumerate(df.values, 2):
        for col_num, cell_value in enumerate(row_data, 1):
            cell = worksheet.cell(row=row_num, column=col_num, value=cell_value)
            cell.border = thin_border
            
            # Verifica se é uma linha de cabeçalho de bloco
            if col_num == 1 and cell_value in blocos:
                cell.font = font_bloco
                cell.fill = fill_bloco
                cell.alignment = align_center
            else:
                cell.font = font_body
                if col_num == 1:
                    cell.alignment = align_left
                else:
                    cell.alignment = align_center
                    if cell_value and isinstance(cell_value, str) and cell_value.strip() != "":
                        if col_num == 2:
                            cell.fill = fill_b
                        elif col_num == 3:
                            cell.fill = fill_c
    
    # Mescla células das linhas de cabeçalho dos blocos
    for row_num, row_data in enumerate(df.values, 2):
        if row_data[0] in blocos:
            worksheet.merge_cells(f'A{row_num}:C{row_num}')
    
    worksheet.column_dimensions[get_column_letter(1)].width = 50
    worksheet.column_dimensions[get_column_letter(2)].width = 30
    worksheet.column_dimensions[get_column_letter(3)].width = 30
    worksheet.row_dimensions[1].height = 30

    workbook.save(nome_arquivo_saida)
    print(f"\n✅ Planilha de resumo criada com sucesso: '{nome_arquivo_saida}'")
    return nome_arquivo_saida

def main():
    """
    Função principal que orquestra a execução do script.
    """
    if len(sys.argv) < 2:
        print("❌ Erro: É necessário fornecer o caminho da planilha Excel como argumento.")
        print("   Uso: python analisador-sommos-tabela2_final.py <caminho_para_sua_planilha.xlsx>")
        sys.exit(1)
        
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
