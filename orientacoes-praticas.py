# -*- coding: utf-8 -*-
# GERADOR DE ORIENTAÇÕES PRÁTICAS PERSONALIZADAS
# Instruções:
# 1. Salve este código como gerador_orientacoes.py
# 2. Instale as dependências: pip install openpyxl pandas
# 3. Execute no terminal: python gerador_orientacoes.py <caminho_para_tabela_resumo.xlsx>

import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import datetime
import sys
import re

def extrair_nome_paciente(nome_arquivo):
    """
    Extrai o nome do paciente do nome do arquivo da tabela resumo.
    """
    # Remove extensão e timestamp
    nome_base = nome_arquivo.replace('.xlsx', '')
    # Remove timestamp (padrão: _YYYY-MM-DD_HH-MM-SS)
    nome_limpo = re.sub(r'_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}$', '', nome_base)
    nome_limpo = nome_limpo.replace('tabela_genetica_resumo_', '')
    return nome_limpo if nome_limpo else "PACIENTE"

def analisar_resultados_tabela(caminho_arquivo):
    """
    Analisa a tabela resumo e extrai os resultados para gerar orientações.
    """
    try:
        df = pd.read_excel(caminho_arquivo)
    except Exception as e:
        print(f"Erro ao ler arquivo: {e}")
        return None
    
    resultados = {
        'metabolismo': {},
        'dieta': {},
        'emagrecimento': {},
        'sono': {}
    }
    
    categoria_atual = None
    
    for index, row in df.iterrows():
        caracteristica = str(row['CARACTERÍSTICA']).strip()
        prob_comum = str(row['Probabilidade Comum']).strip()
        prob_maior = str(row['Probabilidade Maior']).strip()
        
        # Identifica mudança de categoria
        if caracteristica.upper() in ['METABOLISMO', 'DIETA', 'EMAGRECIMENTO', 'SONO']:
            categoria_atual = caracteristica.lower()
            continue
        
        if categoria_atual and caracteristica not in ['nan', '']:
            # Determina qual probabilidade está preenchida
            if prob_comum and prob_comum != 'nan':
                valor = prob_comum
                tipo = 'comum'
            elif prob_maior and prob_maior != 'nan':
                valor = prob_maior
                tipo = 'maior'
            else:
                continue
                
            resultados[categoria_atual][caracteristica] = {
                'valor': valor,
                'tipo': tipo
            }
    
    return resultados

def gerar_orientacoes_metabolismo(dados):
    """
    Gera orientações específicas para metabolismo.
    """
    orientacoes = []
    
    for caracteristica, info in dados.items():
        if 'obesidade' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Exercícios regulares obrigatórios (5x/semana mínimo)")
                orientacoes.append("• Monitoramento de peso semanal")
            else:
                orientacoes.append("• Exercícios regulares (3-4x/semana)")
                
        elif 'perder peso' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Buscar acompanhamento nutricional especializado")
                orientacoes.append("• Incluir HIIT na rotina de exercícios")
            else:
                orientacoes.append("• Dietas convencionais podem funcionar bem")
                
        elif 'taxa metabólica' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Evitar jejuns prolongados")
                orientacoes.append("• Priorizar treino de força para preservar massa muscular")
                
        elif 'metabolismo dependente' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Manter horários regulares de refeições")
                orientacoes.append("• Evitar dietas muito restritivas")
                
        elif 'massa muscular' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Treino de força intensivo e progressivo")
                orientacoes.append("• Aumentar consumo de proteínas (1.6-2.2g/kg)")
            else:
                orientacoes.append("• Treino de força moderado já é eficaz")
                
        elif 'antioxidante' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Alimentos antioxidantes diários: frutas vermelhas, vegetais escuros")
                orientacoes.append("• Considerar suplementação antioxidante")
    
    return orientacoes

def gerar_orientacoes_dieta(dados):
    """
    Gera orientações específicas para dieta.
    """
    orientacoes = []
    
    for caracteristica, info in dados.items():
        if 'saciedade' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Mastigar devagar e fazer refeições sem distrações")
                orientacoes.append("• Incluir fibras e proteínas em todas as refeições")
                
        elif 'sabor doce' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Atenção especial ao consumo de açúcares")
                orientacoes.append("• Usar adoçantes naturais com moderação")
                
        elif 'gorduroso' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Medir porções de gordura com precisão")
                orientacoes.append("• Preferir gorduras de qualidade: azeite, abacate, oleaginosas")
            else:
                orientacoes.append("• Boa percepção natural de gorduras")
                
        elif 'lactose' in caracteristica.lower():
            if 'intolerante' in info['valor'].lower():
                orientacoes.append("• Evitar laticínios ou usar produtos sem lactose")
                orientacoes.append("• Atenção ao cálcio: vegetais escuros, sardinha, gergelim")
            else:
                orientacoes.append("• Laticínios podem ser consumidos normalmente")
                
        elif 'glúten' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Reduzir consumo de glúten gradualmente")
                orientacoes.append("• Observar sintomas após consumo de trigo/glúten")
    
    return orientacoes

def gerar_orientacoes_emagrecimento(dados):
    """
    Gera orientações específicas para emagrecimento.
    """
    orientacoes = []
    
    for caracteristica, info in dados.items():
        if 'exercício' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Exercícios são sua principal ferramenta de emagrecimento")
                orientacoes.append("• Priorizar treinos intensos e regulares")
            else:
                orientacoes.append("• Combinar exercícios com ajustes na dieta")
                
        elif 'carboidratos' in caracteristica.lower() and 'noite' not in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Dieta low-carb pode ser muito eficaz")
                orientacoes.append("• Carboidratos complexos em pequenas quantidades")
            else:
                orientacoes.append("• Carboidratos podem fazer parte da dieta")
                
        elif 'noite' in caracteristica.lower():
            if info['tipo'] == 'comum':
                orientacoes.append("• Evitar carboidratos após 18h")
                orientacoes.append("• Jantar com foco em proteínas e vegetais")
                
        elif 'proteínas' in caracteristica.lower():
            if 'boa' in info['valor'].lower():
                orientacoes.append("• Dieta rica em proteínas é ideal para você")
                orientacoes.append("• Incluir proteína em todas as refeições")
                
        elif 'low fat' in caracteristica.lower():
            if 'boa' in info['valor'].lower():
                orientacoes.append("• Dieta com restrição de gorduras pode funcionar bem")
                orientacoes.append("• Focar em carboidratos complexos e proteínas")
                
        elif 'mediterrâneo' in caracteristica.lower():
            if 'boa' in info['valor'].lower():
                orientacoes.append("• Dieta mediterrânea é ideal: azeite, peixes, vegetais")
                orientacoes.append("• Incluir oleaginosas e frutas regularmente")
                
        elif 'calórica' in caracteristica.lower():
            if info['tipo'] == 'maior':
                orientacoes.append("• Restrição calórica controlada pode ser muito eficaz")
                orientacoes.append("• Déficit calórico de 300-500 kcal/dia")
    
    return orientacoes

def gerar_orientacoes_sono(dados):
    """
    Gera orientações específicas para sono/cronótipo.
    """
    orientacoes = []
    
    for caracteristica, info in dados.items():
        if 'cronótipo' in caracteristica.lower():
            valor = info['valor'].lower()
            if 'diurno' in valor:
                orientacoes.append("• Treinar de manhã (6h-10h) - melhor horário")
                orientacoes.append("• Café da manhã reforçado")
                orientacoes.append("• Dormir antes das 22h")
                orientacoes.append("• Evitar exercícios intensos após 18h")
            elif 'vespertino' in valor:
                orientacoes.append("• Treinar à tarde/noite (16h-20h)")
                orientacoes.append("• Jantar pode ser mais substancial")
                orientacoes.append("• Horário de dormir mais tarde (23h-0h)")
            elif 'intermediário' in valor:
                orientacoes.append("• Flexibilidade nos horários de treino")
                orientacoes.append("• Refeições equilibradas ao longo do dia")
                orientacoes.append("• Dormir entre 22h-23h")
    
    return orientacoes

def criar_documento_orientacoes(resultados, nome_paciente):
    """
    Cria documento Excel com orientações personalizadas.
    """
    # Gerar orientações por categoria
    orientacoes_metabolismo = gerar_orientacoes_metabolismo(resultados['metabolismo'])
    orientacoes_dieta = gerar_orientacoes_dieta(resultados['dieta'])
    orientacoes_emagrecimento = gerar_orientacoes_emagrecimento(resultados['emagrecimento'])
    orientacoes_sono = gerar_orientacoes_sono(resultados['sono'])
    
    # Criar workbook
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = "Orientações Práticas"
    
    # Estilos
    title_font = Font(bold=True, size=16, color="FFFFFF")
    header_font = Font(bold=True, size=14, color="FFFFFF")
    body_font = Font(size=11)
    title_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                   top=Side(style='thin'), bottom=Side(style='thin'))
    
    current_row = 1
    
    # Título principal
    worksheet[f'A{current_row}'] = f'ORIENTAÇÕES PRÁTICAS PERSONALIZADAS - {nome_paciente.upper()}'
    worksheet.merge_cells(f'A{current_row}:B{current_row}')
    worksheet[f'A{current_row}'].font = title_font
    worksheet[f'A{current_row}'].fill = title_fill
    worksheet[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
    worksheet[f'A{current_row}'].border = border
    current_row += 2
    
    # Data de geração
    worksheet[f'A{current_row}'] = f'Gerado em: {datetime.now().strftime("%d/%m/%Y às %H:%M")}'
    worksheet[f'A{current_row}'].font = Font(size=10, italic=True)
    current_row += 2
    
    # Aviso importante
    worksheet[f'A{current_row}'] = 'IMPORTANTE: Estas orientações são baseadas em predisposições genéticas.'
    worksheet[f'A{current_row+1}'] = 'Implemente gradualmente com acompanhamento profissional.'
    worksheet[f'A{current_row}'].font = Font(bold=True, color="CC0000")
    worksheet[f'A{current_row+1}'].font = Font(bold=True, color="CC0000")
    current_row += 3
    
    # Função para adicionar seção
    def adicionar_secao(titulo, orientacoes_lista):
        nonlocal current_row
        if not orientacoes_lista:
            return
            
        # Cabeçalho da seção
        worksheet[f'A{current_row}'] = titulo
        worksheet.merge_cells(f'A{current_row}:B{current_row}')
        worksheet[f'A{current_row}'].font = header_font
        worksheet[f'A{current_row}'].fill = header_fill
        worksheet[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
        worksheet[f'A{current_row}'].border = border
        current_row += 1
        
        # Orientações
        for orientacao in orientacoes_lista:
            worksheet[f'A{current_row}'] = orientacao
            worksheet[f'A{current_row}'].font = body_font
            worksheet[f'A{current_row}'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            current_row += 1
        current_row += 1
    
    # Adicionar seções
    adicionar_secao('METABOLISMO', orientacoes_metabolismo)
    adicionar_secao('DIETA', orientacoes_dieta)
    adicionar_secao('EMAGRECIMENTO', orientacoes_emagrecimento)
    adicionar_secao('SONO E CRONÓTIPO', orientacoes_sono)
    
    # Resumo executivo
    worksheet[f'A{current_row}'] = 'RESUMO EXECUTIVO'
    worksheet.merge_cells(f'A{current_row}:B{current_row}')
    worksheet[f'A{current_row}'].font = header_font
    worksheet[f'A{current_row}'].fill = header_fill
    worksheet[f'A{current_row}'].alignment = Alignment(horizontal='center', vertical='center')
    worksheet[f'A{current_row}'].border = border
    current_row += 1
    
    # Gerar resumo baseado nos pontos principais
    resumo = []
    if orientacoes_sono:
        cronótipo_info = [o for o in orientacoes_sono if 'treinar' in o.lower()]
        if cronótipo_info:
            resumo.append(cronótipo_info[0])
    
    if orientacoes_emagrecimento:
        estrategia_principal = [o for o in orientacoes_emagrecimento if any(palavra in o.lower() for palavra in ['low-carb', 'proteínas', 'exercícios'])]
        if estrategia_principal:
            resumo.append(estrategia_principal[0])
    
    if orientacoes_metabolismo:
        metabolismo_principal = [o for o in orientacoes_metabolismo if any(palavra in o.lower() for palavra in ['exercícios', 'antioxidantes'])]
        if metabolismo_principal:
            resumo.append(metabolismo_principal[0])
    
    if not resumo:
        resumo = ['• Manter alimentação equilibrada e exercícios regulares']
    
    for item in resumo:
        worksheet[f'A{current_row}'] = item
        worksheet[f'A{current_row}'].font = Font(bold=True, size=11)
        current_row += 1
    
    # Ajustar larguras das colunas
    worksheet.column_dimensions['A'].width = 80
    worksheet.column_dimensions['B'].width = 20
    
    # Salvar arquivo
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    nome_arquivo = f'orientacoes_praticas_{nome_paciente}_{timestamp}.xlsx'
    workbook.save(nome_arquivo)
    
    return nome_arquivo

def main():
    """
    Função principal do gerador de orientações.
    """
    if len(sys.argv) < 2:
        print("❌ Erro: É necessário fornecer o caminho da tabela resumo.")
        print("   Uso: python gerador_orientacoes.py <caminho_para_tabela_resumo.xlsx>")
        sys.exit(1)
    
    caminho_arquivo = sys.argv[1]
    nome_paciente = extrair_nome_paciente(caminho_arquivo.split('/')[-1])
    
    print(f"📋 Analisando resultados para: {nome_paciente}")
    
    resultados = analisar_resultados_tabela(caminho_arquivo)
    
    if not resultados:
        print("❌ Erro ao analisar a tabela resumo.")
        return
    
    print("💡 Gerando orientações personalizadas...")
    
    nome_arquivo_orientacoes = criar_documento_orientacoes(resultados, nome_paciente)
    
    print(f"✅ Orientações geradas com sucesso: {nome_arquivo_orientacoes}")
    print("\n🎯 Documento contém orientações práticas baseadas no perfil genético do paciente.")

if __name__ == "__main__":
    main()
