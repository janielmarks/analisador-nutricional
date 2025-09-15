#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime
import PyPDF2
import re
import sys

def encontrar_pagina_para_titulo(texto_por_pagina, titulo_caracteristica):
    """
    Esta função busca o número da página para um título de característica em sua seção detalhada.
    """
    padrao_titulo = r'(?i)(?:^|\n)\s*' + re.escape(titulo_caracteristica) + r'\s*(?:\n|$)'
    marcador_detalhe = r'Sua tendência genética:'

    for i, pagina_texto in enumerate(texto_por_pagina):
        if re.search(padrao_titulo, pagina_texto) and re.search(marcador_detalhe, pagina_texto, re.IGNORECASE):
            return i + 1

    if titulo_caracteristica.lower() == "dieta low fat":
        for variacao in ["low fat", "lowfat", "dieta low"]:
            padrao_alternativo = r'(?i)(?:^|\n)\s*.*' + re.escape(variacao) + r'.*\s*(?:\n|$)'
            for i, pagina_texto in enumerate(texto_por_pagina):
                if re.search(padrao_alternativo, pagina_texto) and re.search(marcador_detalhe, pagina_texto, re.IGNORECASE):
                    print(f"Debug: Encontrada 'Dieta low fat' na página {i + 1} usando variação '{variacao}'")
                    return i + 1
            
    return '??'

def extrair_resultado_tendencia_genetica(texto_por_pagina, titulo_caracteristica):
    """
    Busca especificamente o resultado após "Sua tendência genética:" na página da característica.
    """
    padrao_titulo = r'(?i)(?:^|\n)\s*' + re.escape(titulo_caracteristica) + r'\s*(?:\n|$)'
    
    for pagina_texto in texto_por_pagina:
        # Verifica se a página contém o título da característica
        if re.search(padrao_titulo, pagina_texto):
            # Busca por "Sua tendência genética:" e captura o que vem depois
            match = re.search(r'Sua tendência genética:\s*([^\n]+)', pagina_texto, re.IGNORECASE)
            if match:
                return match.group(1).strip()
    
    # Tratamento especial para "Dieta low fat"
    if titulo_caracteristica.lower() == "dieta low fat":
        for variacao in ["low fat", "lowfat", "dieta low"]:
            padrao_alternativo = r'(?i)(?:^|\n)\s*.*' + re.escape(variacao) + r'.*\s*(?:\n|$)'
            for pagina_texto in texto_por_pagina:
                if re.search(padrao_alternativo, pagina_texto):
                    match = re.search(r'Sua tendência genética:\s*([^\n]+)', pagina_texto, re.IGNORECASE)
                    if match:
                        return match.group(1).strip()
    
    return "Não encontrado"

def obter_equivalencia_coluna_d(resultado_encontrado, caracteristica_key):
    """
    Retorna a palavra/frase equivalente que deve ir na coluna D baseado no resultado da coluna C
    e na característica específica.
    """
    # Mapeamento específico por característica baseado no seu exemplo manual
    equivalencias_por_caracteristica = {
        'obesidade': {
            'normal': 'Maior',
            'maior': 'Normal'
        },
        'perder_peso': {
            'menor dificuldade': 'Maior dificuldade',
            'maior dificuldade': 'Menor dificuldade'
        },
        'balanco_energetico': {
            'risco normal': 'Risco maior',
            'risco maior': 'Risco normal'
        },
        'metabolismo': {
            'metabolismo normal': 'Metabolismo lento',
            'metabolismo rápido': 'Metabolismo normal',
            'metabolismo lento': 'Metabolismo normal',
            'metabolismo médio': 'Metabolismo normal'
        },
        'massa_muscular': {
            'maior ganho': 'Menor ganho',
            'menor ganho': 'Maior ganho'
        },
        'capacidade_antioxidante': {
            'normal': 'Reduzida',
            'reduzida': 'Normal'
        },
        'saciedade': {
            'normal': 'Dificuldade maior',
            'dificuldade maior': 'Normal'
        },
        'sensibilidade_acucar': {
            'normal': 'Diminuída',
            'diminuída': 'Normal'
        },
        'percepcao_gordura': {
            'alta': 'Baixa',
            'baixa': 'Alta'
        },
        'lactose': {
            'tolerante': 'Intolerante',
            'intolerante': 'Tolerante'
        },
        'gluten': {
            'risco moderado': 'Risco normal',
            'risco maior': 'Risco normal',
            'risco normal': 'Risco maior'
        },
        'perda_gordura_exercicio': {
            'normal': 'Maior',
            'maior': 'Normal'
        },
        'carboidratos': {
            'sensibilidade normal': 'Sensibilidade maior',
            'sensibilidade maior': 'Sensibilidade normal'
        },
        'carboidratos_noturno': {
            'resposta positiva': 'Resposta negativa',
            'resposta negativa': 'Resposta positiva'
        },
        'proteina': {
            'resposta normal': 'Resposta boa',
            'resposta boa': 'Resposta normal'
        },
        'dieta_low_fat': {
            'resposta normal': 'Boa resposta',
            'boa resposta': 'Resposta normal'
        },
        'dieta_mediterraneo': {
            'resposta normal': 'Boa resposta',
            'boa resposta': 'Resposta normal'
        },
        'restricao_calorica': {
            'resposta normal': 'Melhor resposta',
            'melhor resposta': 'Resposta normal',
            'normal': 'Melhor resposta'
        }
    }
    
    resultado_lower = resultado_encontrado.lower().strip()
    
    # Busca a equivalência específica para a característica
    if caracteristica_key in equivalencias_por_caracteristica:
        equivalencias = equivalencias_por_caracteristica[caracteristica_key]
        
        # Busca exata
        if resultado_lower in equivalencias:
            return equivalencias[resultado_lower]
        
        # Busca por palavras-chave dentro do resultado
        for chave, valor in equivalencias.items():
            if chave in resultado_lower:
                return valor
    
    # Se não encontrou equivalência específica, retorna uma mensagem
    return "Alternativa não mapeada"

def classificar_resultado_para_innata(resultado_sommos, caracteristica_key=None):
    """
    Classifica o resultado do Sommos e retorna os valores para as colunas C e D da linha Innata.
    """
    resultado_lower = resultado_sommos.lower().strip()
    
    # Lógica específica para massa muscular
    if caracteristica_key == 'massa_muscular':
        if 'maior ganho' in resultado_lower:
            return "Probabilidade comum", "Probabilidade maior"
        elif 'menor ganho' in resultado_lower:
            return "Probabilidade maior", "Probabilidade comum"
    
    # Palavras que indicam "Probabilidade comum"
    palavras_comum = [
        'normal', 'menor dificuldade', 'risco normal', 'risco moderado',
        'metabolismo normal', 'metabolismo médio', 'menor ganho', 'baixa',
        'tolerante', 'sensibilidade normal', 'resposta normal', 'resposta positiva'
    ]
    
    # Palavras que indicam "Probabilidade maior"
    palavras_maior = [
        'maior', 'maior dificuldade', 'risco maior', 'metabolismo lento',
        'metabolismo rápido', 'maior ganho', 'reduzida', 'dificuldade maior',
        'diminuída', 'alta', 'intolerante', 'sensibilidade maior',
        'resposta negativa', 'resposta boa', 'boa resposta', 'melhor resposta'
    ]
    
    # Verifica se alguma palavra de "comum" está presente
    for palavra in palavras_comum:
        if palavra in resultado_lower:
            return "Probabilidade comum", "Probabilidade maior"
    
    # Verifica se alguma palavra de "maior" está presente
    for palavra in palavras_maior:
        if palavra in resultado_lower:
            return "Probabilidade maior", "Probabilidade comum"
    
    # Se não encontrou correspondência, retorna valores padrão
    return "Probabilidade comum", "Probabilidade maior"

def extrair_resultados_caracteristicas(texto_por_pagina):
    """
    Extrai os resultados de cada característica buscando diretamente por "Sua tendência genética".
    """
    resultados = {}
    
    caracteristicas_mapeamento = {
        'obesidade': {'sommos': 'Risco à obesidade', 'innata': 'Tendência geral à obesidade', 'possibilidades': ['Normal', 'Maior']},
        'perder_peso': {'sommos': 'Dificuldade em perder peso', 'innata': 'Dificuldade em perder peso com dietas', 'possibilidades': ['Menor dificuldade', 'Maior dificuldade']},
        'balanco_energetico': {'sommos': 'Balanço energético', 'innata': 'Redução da taxa metabólica basal', 'possibilidades': ['Risco normal', 'Risco maior']},
        'metabolismo': {'sommos': 'Metabolismo', 'innata': 'Redução do metabolismo dependente de leptina', 'possibilidades': ['Metabolismo normal', 'Metabolismo lento']},
        'massa_muscular': {'sommos': 'Ganho de massa muscular', 'innata': 'Dificuldade em ganhar massa muscular ao praticar exercício', 'possibilidades': ['Maior ganho', 'Menor ganho']},
        'capacidade_antioxidante': {'sommos': 'Capacidade antioxidante', 'innata': 'Redução na capacidade antioxidante', 'possibilidades': ['Normal', 'Reduzida']},
        'saciedade': {'sommos': 'Saciedade', 'innata': 'Lentidão em sentir saciedade após as refeições', 'possibilidades': ['Normal', 'Dificuldade maior']},
        'sensibilidade_acucar': {'sommos': 'Sensibilidade ao açúcar', 'innata': 'Redução na sensibilidade ao sabor doce da comida', 'possibilidades': ['Normal', 'Diminuída']},
        'percepcao_gordura': {'sommos': 'Percepção à gordura', 'innata': 'Redução na sensibilidade ao sabor/aspecto gorduroso da comida', 'possibilidades': ['Alta', 'Baixa']},
        'lactose': {'sommos': 'Intolerância à lactose', 'innata': 'Intolerância à lactose', 'possibilidades': ['Tolerante', 'Intolerante']},
        'gluten': {'sommos': 'Intolerância ao glúten', 'innata': 'Intolerância ao glúten', 'possibilidades': ['moderado', 'Maior/muito maior']},
        'perda_gordura_exercicio': {'sommos': 'Perda de gordura em resposta ao exercício', 'innata': 'Emagrecer em resposta ao exercício', 'possibilidades': ['Normal', 'Maior']},
        'carboidratos': {'sommos': 'Carboidratos', 'innata': 'Emagrecer com dieta restrita em carboidratos', 'possibilidades': ['Sensibilidade normal', 'Sensibilidade maior']},
        'carboidratos_noturno': {'sommos': 'Ingestão noturna de carboidratos', 'innata': 'Emagrecer evitando carboidratos especificamente no turno da noite', 'possibilidades': ['Resposta positiva', 'Resposta negativa']},
        'proteina': {'sommos': 'Proteína', 'innata': 'Emagrecer com dieta rica em proteínas', 'possibilidades': ['Resposta normal', 'Resposta boa']},
        'dieta_low_fat': {'sommos': 'Dieta low fat', 'innata': 'Emagrecer com dieta restrita em gorduras (low fat)', 'possibilidades': ['Resposta normal', 'Boa resposta']},
        'dieta_mediterraneo': {'sommos': 'Dieta do mediterrâneo', 'innata': 'Emagrecer com dieta do mediterrâneo', 'possibilidades': ['Resposta normal', 'Boa resposta']},
        'restricao_calorica': {'sommos': 'Restrição calórica', 'innata': 'Emagrecer com dieta de restrição calórica', 'possibilidades': ['Normal', 'Melhor resposta']},
        'cronotipo': {'sommos': 'Cronótipo', 'innata': 'Cronótipo', 'possibilidades': ['Preferência diurna', 'Preferência intermediária', 'Preferência vespertina'], 'especial': True}
    }

    for key, info in caracteristicas_mapeamento.items():
        try:
            # Busca o resultado diretamente após "Sua tendência genética:"
            resultado = extrair_resultado_tendencia_genetica(texto_por_pagina, info['sommos'])
            
            if resultado != "Não encontrado":
                # Busca o número da página
                pagina = encontrar_pagina_para_titulo(texto_por_pagina, info['sommos'])
                caracteristica_com_pagina = f"{info['sommos']} (pag {pagina})"
                
                # Obter equivalência para coluna D
                if info.get('especial', False):  # Cronótipo - mantém lógica especial
                    # Para cronótipo, ainda usa as outras possibilidades
                    todas_possibilidades = info['possibilidades']
                    alternativas = [p for p in todas_possibilidades if p.lower() != resultado.lower()]
                    resultados[key] = {
                        'caracteristica_sommos': caracteristica_com_pagina,
                        'resultado': resultado,
                        'caracteristica_innata': info['innata'],
                        'possibilidades': info['possibilidades'],
                        'alternativas': alternativas,
                        'especial': True
                    }
                else:
                    # Para outras características, usa o mapeamento de equivalências específico
                    equivalencia_d = obter_equivalencia_coluna_d(resultado, key)
                    resultados[key] = {
                        'caracteristica_sommos': caracteristica_com_pagina,
                        'resultado': resultado,
                        'equivalencia_d': equivalencia_d,
                        'possibilidades': info['possibilidades'],
                        'caracteristica_innata': info['innata']
                    }
        except Exception as e:
            print(f"Erro ao processar {key}: {str(e)}")
            
    return resultados

def extrair_dados_exame_pdf(arquivo_pdf):
    """
    Extrai todas as informações necessárias do arquivo PDF.
    """
    try:
        with open(arquivo_pdf, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            
            texto_por_pagina = [pdf_reader.pages[i].extract_text() for i in range(len(pdf_reader.pages))]
            texto_completo = "\n".join(texto_por_pagina)
            
            nome_match = re.search(r'Nome\s*\n*([A-ZÀÁÉÇ ÕÇ\s]+)\n', texto_completo)
            nome = nome_match.group(1).strip() if nome_match else "PACIENTE_NAO_IDENTIFICADO"
            
            sexo_match = re.search(r'Sexo\s+biológico\s*\n*(\w+)', texto_completo)
            sexo = sexo_match.group(1).strip() if sexo_match else "Não informado"
            
            data_match = re.search(r'Data\s+de\s+nascimento\s*\n*(\d{2}/\d{2}/\d{4})', texto_completo)
            data_nascimento = data_match.group(1).strip() if data_match else "Não informada"
            
            info_paciente = {'nome': nome, 'sexo': sexo, 'data_nascimento': data_nascimento}
            
            resultados = extrair_resultados_caracteristicas(texto_por_pagina)
            
            return info_paciente, resultados
            
    except Exception as e:
        print(f"Erro ao ler o PDF: {str(e)}")
        return None, None

def criar_planilha_comparativa(arquivo_pdf=None):
    """
    Cria a planilha Excel com os dados extraídos e formatados.
    """
    if not arquivo_pdf:
        print("Erro: É necessário fornecer um arquivo PDF do exame.")
        return None
    
    info_paciente, resultados = extrair_dados_exame_pdf(arquivo_pdf)
    
    if not info_paciente or not resultados:
        print("Erro: Não foi possível extrair as informações do PDF.")
        return None
    
    nome_arquivo = info_paciente['nome'].replace(' ', '_').upper()
    filename = f'{nome_arquivo}_COMPARATIVO_{datetime.now().strftime("%Y%m%d")}.xlsx'
    
    print(f"Paciente identificado: {info_paciente['nome']}")
    
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = 'Comparativo'
    
    # Estilos
    header_font = Font(bold=True, color="000000")
    header_alignment = Alignment(horizontal="center", vertical="center")
    title_font = Font(bold=True, size=14)
    title_alignment = Alignment(horizontal="center", vertical="center")
    info_font = Font(bold=False, size=11)
    info_alignment = Alignment(horizontal="left", vertical="center")
    sommos_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    innata_fill = PatternFill(fill_type=None)
    border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    
    # Cabeçalho do arquivo
    worksheet['A1'] = 'LISTA DAS CARACTERÍSTICAS MAIS RELEVANTES DO EXAME SOMMOS'
    worksheet['A2'] = 'PARA EMAGRECIMENTO SAUDÁVEL E CORRELAÇÃO COM INNATA'
    worksheet.merge_cells('A1:E1'); worksheet['A1'].font = title_font; worksheet['A1'].alignment = title_alignment
    worksheet.merge_cells('A2:E2'); worksheet['A2'].font = title_font; worksheet['A2'].alignment = title_alignment
    
    worksheet['A4'] = f'Nome: {info_paciente["nome"]}'
    worksheet['A5'] = f'Sexo: {info_paciente["sexo"]}'
    worksheet['A6'] = f'Data de Nascimento: {info_paciente["data_nascimento"]}'
    for row in range(4, 7):
        worksheet[f'A{row}'].font = info_font; worksheet[f'A{row}'].alignment = info_alignment

    current_row = 8
    
    for key, dados in resultados.items():
        is_special = dados.get('especial', False)
        header_cols = ['A', 'B', 'C', 'D', 'E'] if is_special else ['A', 'B', 'C', 'D']
        
        # Cabeçalho do Bloco
        worksheet[f'A{current_row}'] = 'EXAME'
        worksheet[f'B{current_row}'] = 'CARACTERÍSTICA'
        worksheet[f'C{current_row}'] = 'POSSIBILIDADE 1'
        worksheet[f'D{current_row}'] = 'POSSIBILIDADE 2'
        if is_special:
            worksheet[f'E{current_row}'] = 'POSSIBILIDADE 3'

        for col in header_cols:
            cell = worksheet[f'{col}{current_row}']
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = border
        current_row += 1
        
        # Linha Sommos - Coluna C sempre recebe o resultado extraído após "Sua tendência genética:"
        worksheet[f'A{current_row}'] = 'Sommos'
        worksheet[f'B{current_row}'] = dados['caracteristica_sommos']
        worksheet[f'C{current_row}'] = dados['resultado']  # Resultado direto do PDF
        
        # Preenche a coluna D
        if is_special:
            # Para cronótipo, usa as alternativas
            alternativas = dados['alternativas']
            worksheet[f'D{current_row}'] = alternativas[0] if len(alternativas) > 0 else ""
            if len(alternativas) > 1:
                worksheet[f'E{current_row}'] = alternativas[1]
            else:
                worksheet[f'E{current_row}'] = ""
        else:
            # Para outras características, usa a equivalência mapeada
            worksheet[f'D{current_row}'] = dados['equivalencia_d']
        
        for col in header_cols:
            cell = worksheet[f'{col}{current_row}']
            cell.fill = sommos_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        current_row += 1

        # Linha Innata
        worksheet[f'A{current_row}'] = 'Innata'
        worksheet[f'B{current_row}'] = dados['caracteristica_innata']
        
        if is_special:
            # Para cronótipo, usa o mapeamento Sommos -> Innata
            if key == 'cronotipo':
                # Mapeamento Sommos -> Innata
                mapa_cronotipo = {
                    'preferência diurna': 'Diurno',
                    'preferência intermediária': 'Intermediário',
                    'preferência vespertina': 'Vespertino'
                }
                resultado_sommos = dados['resultado'].lower().strip()
                resposta_innata = mapa_cronotipo.get(resultado_sommos, "Não mapeado")
                worksheet[f'C{current_row}'] = resposta_innata
                # Preenche as demais colunas com as alternativas
                alternativas = [v for k, v in mapa_cronotipo.items() if v != resposta_innata]
                worksheet[f'D{current_row}'] = alternativas[0] if len(alternativas) > 0 else ""
                worksheet[f'E{current_row}'] = alternativas[1] if len(alternativas) > 1 else ""
            else:
                # Para outras características especiais (se houver)
                possibilidades = dados['possibilidades']
                for i, col in enumerate(['C', 'D', 'E']):
                    worksheet[f'{col}{current_row}'] = possibilidades[i]
        else:
            # Para características não especiais, usa a nova lógica de classificação
            # Passando a chave da característica para a função
            coluna_c, coluna_d = classificar_resultado_para_innata(dados['resultado'], key)
            worksheet[f'C{current_row}'] = coluna_c
            worksheet[f'D{current_row}'] = coluna_d

        for col in header_cols:
            cell = worksheet[f'{col}{current_row}']
            cell.fill = innata_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        
        current_row += 3

    # Ajustes finais na planilha
    worksheet.column_dimensions['A'].width = 15
    worksheet.column_dimensions['B'].width = 60
    worksheet.column_dimensions['C'].width = 25
    worksheet.column_dimensions['D'].width = 25
    worksheet.column_dimensions['E'].width = 25
    worksheet.row_dimensions[1].height = 25
    worksheet.row_dimensions[2].height = 25
    
    workbook.save(filename)
    
    print(f"Planilha criada com sucesso: {filename}")
    print(f"Total de características analisadas: {len(resultados)}")
    
    print("\nResultados encontrados:")
    for key, dados in resultados.items():
        if dados.get('especial', False):
            print(f"{key}: '{dados['resultado']}' -> Alternativas: {dados['alternativas']}")
        else:
            print(f"{key}: '{dados['resultado']}' -> Equivalência D: '{dados['equivalencia_d']}'")
    
    return filename
    
if __name__ == "__main__":
    try:
        if len(sys.argv) < 2:
            print("Erro: É necessário fornecer o caminho do arquivo PDF do exame como argumento.")
            print("Uso: python seu_script.py caminho/para/o/exame.pdf")
            sys.exit(1)
            
        arquivo_pdf = sys.argv[1]
        print(f"Processando arquivo: {arquivo_pdf}")
        
        filename = criar_planilha_comparativa(arquivo_pdf)
        if filename:
            print("\n✓ Processamento concluído com sucesso!")
            print(f"✓ Arquivo salvo como: {filename}")
        else:
            print("\n✗ Erro durante o processamento")
            
    except Exception as e:
        print(f"\n✗ Erro fatal durante o processamento: {str(e)}")
        raise
