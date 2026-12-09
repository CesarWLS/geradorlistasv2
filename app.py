import streamlit as st
import pandas as pd
import docx
from docxtpl import DocxTemplate
from docxcompose.composer import Composer
from datetime import date, timedelta, datetime
import re
import io
import os
import json
import math
import openpyxl
from openpyxl.cell.cell import MergedCell
from copy import copy, deepcopy
import holidays
from PIL import Image as PILImage

# Nomes exatos dos arquivos que devem estar na mesma pasta
MODELO_PADRAO_NOME = "MODELOLISTA.xlsx"
MODELO_UNIMED_VITORIA_NOME = "MODELO_UNIMED_VITORIA.xlsx"
MODELO_UNIMED_VITORIA_RESP_NOME = "MODELO_UNIMED_VITORIA_RESP.xlsx"
MODELO_UNIMED_CNU_NOME = "MODELO_UNIMED_CNU.xlsx"
MODELO_DESPERTARE_NOME = "MODELO_DESPERTARE.docx"
ARQUIVO_TUSS_PADRAO = "CODIGOS TUSS PADRÃO.txt"
ARQUIVO_UNIDADES = "unidades.json"
ARQUIVO_LOGO = "Logo.png"

# Expressão Regular flexível (Lê "17:00", "17h", "17H", "17h50" e separadores como "-", "às", "as")
PADRAO_BUSCA_HORARIO = r'(?:[0-2]?\d)(?::[0-5]\d|[hH](?:[0-5]\d)?)\s*(?:às|as|-|–|—)\s*(?:[0-2]?\d)(?::[0-5]\d|[hH](?:[0-5]\d)?)'

MESES_PT = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro"
}

# ==========================================
# FUNÇÕES AUXILIARES E DE FORMATAÇÃO
# ==========================================

def carregar_unidades():
    if os.path.exists(ARQUIVO_UNIDADES):
        try:
            with open(ARQUIVO_UNIDADES, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            st.error(f"Erro ao ler '{ARQUIVO_UNIDADES}': Verifique a formatação JSON (vírgulas e dois-pontos). Detalhe: {e}")
    return {}

def carregar_tuss_padrao():
    tuss_padrao = {}
    if os.path.exists(ARQUIVO_TUSS_PADRAO):
        with open(ARQUIVO_TUSS_PADRAO, 'r', encoding='utf-8') as f:
            for linha in f:
                if '=' in linha:
                    chave, valor = linha.split('=', 1)
                    tuss_padrao[chave.strip().upper()] = valor.strip()
        
        if "ABA" in tuss_padrao and "PSICOLOGIA ABA" not in tuss_padrao:
            tuss_padrao["PSICOLOGIA ABA"] = tuss_padrao["ABA"]
            
    return tuss_padrao

def limpar_especialidade(texto):
    texto_limpo = re.sub(r'\(.*?\)', '', texto).strip()
    abreviacoes = {
        "TO": "Terapia Ocupacional",
        "FISIO": "Fisioterapia",
        "FONO": "Fonoaudiologia",
        "NUTRI": "Nutrição",
        "MUSICA": "Musicoterapia",
        "MÚSICA": "Musicoterapia",
        "ABA": "Psicologia ABA"
    }
    return abreviacoes.get(texto_limpo.upper(), texto_limpo)

def limpar_nome_arquivo(nome):
    nome_limpo = re.sub(r'[\\/*?:_\|\[\]]', '', nome)
    return re.sub(r'\s+', ' ', nome_limpo).strip()

def remover_conselho(nome_profissional):
    if not nome_profissional:
        return ""
    padrao_conselho = r'\b(CRP|CREFITO|CRM|COREN|COFFITO|OAB|CREF|CRFa|CRFª|CRN|CRT|CRBM|CBO|ABMT)\b.*'
    nome_limpo = re.sub(padrao_conselho, '', nome_profissional, flags=re.IGNORECASE)
    return re.sub(r'[-\s,/|:_]+$', '', nome_limpo).strip()

def copiar_estilos_celula(origem, destino):
    if origem.font: destino.font = copy(origem.font)
    if origem.border: destino.border = copy(origem.border)
    if origem.fill: destino.fill = copy(origem.fill)
    if origem.number_format: destino.number_format = copy(origem.number_format)
    if origem.alignment: destino.alignment = copy(origem.alignment)

def limpar_style_celula(celula):
    celula.font = None
    celula.border = openpyxl.styles.Border()
    celula.fill = openpyxl.styles.PatternFill(fill_type=None)
    celula.alignment = None

def clonar_aba_com_estilo(wb_modelo, wb_destino, nome_nova_aba, imagens_cache=None, nova_posicao_imagem=None):
    aba_origem = wb_modelo.worksheets[0]
    aba_destino = wb_destino.create_sheet(title=nome_nova_aba)
    aba_destino.views.sheetView[0].showGridLines = True

    for col, col_dim in aba_origem.column_dimensions.items():
        aba_destino.column_dimensions[col].width = col_dim.width

    for row, row_dim in aba_origem.row_dimensions.items():
        aba_destino.row_dimensions[row].height = row_dim.height

    for mesclada in aba_origem.merged_cells.ranges:
        aba_destino.merge_cells(str(mesclada))

    for r in range(1, aba_origem.max_row + 1):
        for c in range(1, aba_origem.max_column + 1):
            cel_origem = aba_origem.cell(row=r, column=c)
            cel_destino = aba_destino.cell(row=r, column=c, value=cel_origem.value)
            copiar_estilos_celula(cel_origem, cel_destino)

    if imagens_cache:
        for img_data in imagens_cache:
            try:
                nova_img = openpyxl.drawing.image.Image(io.BytesIO(img_data))
                nova_img.width = int(nova_img.width * 0.7)
                nova_img.height = int(nova_img.height * 0.7)
                nova_img.anchor = nova_posicao_imagem if nova_posicao_imagem else "E25"
                aba_destino.add_image(nova_img)
            except Exception:
                pass

    return aba_destino

def escrever_celula_segura(aba, row, column, value):
    celula = aba.cell(row=row, column=column)
    if not isinstance(celula, MergedCell):
        celula.value = value

def obter_dicionario_substituicoes(paciente, especialidade, profissional, cartao, senha, dados_unidade, mes_num):
    unidade_nome = dados_unidade.get("UNIDADE", "")
    cnpj = dados_unidade.get("CNPJ", "")
    prestador = dados_unidade.get("PRESTADOR", "")
    endereco = dados_unidade.get("ENDERECO", dados_unidade.get("ENDEREÇO", ""))
    mes_extenso = MESES_PT.get(mes_num, "")

    return {
        "[PACIENTE]": paciente,
        "[ESPECIALIDADE]": especialidade,
        "[TERAPIA]": especialidade,
        "[PROFISSIONAL]": profissional,
        "[TERAPEUTA]": profissional,
        "[CARTÃO]": cartao,
        "[CARTAO]": cartao,
        "[CARTEIRINHA]": cartao,
        "[CODIGO]": cartao,
        "[SENHA]": senha,
        "[UNIDADE]": unidade_nome,
        "[CNPJ]": cnpj,
        "[PRESTADOR]": prestador,
        "[ENDERECO]": endereco,
        "[ENDEREÇO]": endereco,
        "[MÊS]": mes_extenso,
        "[MES]": mes_extenso
    }

def processar_placeholders_e_limpar_x(aba, paciente, especialidade, profissional, cartao, senha, dados_unidade, mes_num, linha_inicio_dados):
    substituicoes = obter_dicionario_substituicoes(
        paciente, especialidade, profissional, cartao, senha, dados_unidade, mes_num
    )

    for r in range(1, aba.max_row + 1):
        for c in range(1, aba.max_column + 1):
            celula = aba.cell(row=r, column=c)
            if isinstance(celula, MergedCell): continue

            valor = celula.value
            if isinstance(valor, str):
                novo_valor = valor
                substituiu = False
                for ph, val_sub in substituicoes.items():
                    if ph in novo_valor.upper():
                        novo_valor = re.compile(re.escape(ph), re.IGNORECASE).sub(str(val_sub), novo_valor)
                        substituiu = True
                
                if substituiu:
                    celula.value = novo_valor
                elif r >= linha_inicio_dados and (valor.strip().lower() == 'x' or valor.strip() == '[]'):
                    celula.value = ""

def processar_placeholders_tabela_horarios_separados(aba, paciente, especialidade, profissional, cartao, senha, dados_unidade, mes_num):
    substituicoes = obter_dicionario_substituicoes(
        paciente, especialidade, profissional, cartao, senha, dados_unidade, mes_num
    )

    for r in range(1, aba.max_row + 1):
        for c in range(1, aba.max_column + 1):
            celula = aba.cell(row=r, column=c)
            if isinstance(celula, MergedCell): continue

            valor = celula.value
            if isinstance(valor, str):
                novo_valor = valor
                for ph, val_sub in substituicoes.items():
                    if ph in novo_valor.upper():
                        novo_valor = re.compile(re.escape(ph), re.IGNORECASE).sub(str(val_sub), novo_valor)
                celula.value = novo_valor

def extrair_minutos_intervalo(h_str):
    padrao = r'([0-2]?\d)(?::([0-5]\d)|[hH]([0-5]\d)?)'
    matches = list(re.finditer(padrao, h_str))
    if len(matches) >= 2:
        try:
            h1 = int(matches[0].group(1))
            m1 = int(matches[0].group(2) or matches[0].group(3) or 0)
            h2 = int(matches[1].group(1))
            m2 = int(matches[1].group(2) or matches[1].group(3) or 0)
            return (h1 * 60 + m1, h2 * 60 + m2)
        except ValueError:
            pass
    return None

def unificar_horarios_seguidos(horarios_lista, retornar_tuplas=False):
    if not horarios_lista: return []

    intervalos = []
    for h in horarios_lista:
        res = extrair_minutos_intervalo(h)
        if res:
            min_inicio, min_fim = res
            intervalos.append({
                'min_ini': min_inicio, 'min_fim': min_fim,
                'str_ini': f"{min_inicio // 60:02d}:{min_inicio % 60:02d}",
                'str_fim': f"{min_fim // 60:02d}:{min_fim % 60:02d}"
            })

    intervalos.sort(key=lambda x: x['min_ini'])
    unificados = []
    for item in intervalos:
        if not unificados:
            unificados.append(item)
        else:
            ultimo = unificados[-1]
            diferenca = item['min_ini'] - ultimo['min_fim']
            if 0 <= diferenca <= 15:
                ultimo['min_fim'] = item['min_fim']
                ultimo['str_fim'] = item['str_fim']
            else:
                unificados.append(item)

    if retornar_tuplas:
        return [(x['str_ini'], x['str_fim']) for x in unificados]
    return [f"{x['str_ini']} às {x['str_fim']}" for x in unificados]

def expandir_horarios_redondos(horarios_lista):
    """
    Exclusivo Unimed Vitória: Não unifica horários. Cada sessão é convertida
    em blocos individuais de 1 hora cheia/redonda.
    """
    if not horarios_lista: return []

    intervalos = []
    for h in horarios_lista:
        res = extrair_minutos_intervalo(h)
        if res:
            intervalos.append(res)

    intervalos.sort(key=lambda x: x[0])
    blocos_redondos = []
    ultimo_fim_alocado = -1

    for min_ini, min_fim in intervalos:
        duracao = max(1, min_fim - min_ini)
        qtd_horas = max(1, round(duracao / 60))

        hora_ini = round(min_ini / 60)
        if hora_ini * 60 < ultimo_fim_alocado:
            hora_ini = ultimo_fim_alocado // 60

        for _ in range(qtd_horas):
            hora_fim = hora_ini + 1
            blocos_redondos.append((f"{hora_ini:02d}:00", f"{hora_fim:02d}:00"))
            hora_ini = hora_fim
            ultimo_fim_alocado = hora_fim * 60

    return blocos_redondos

def data_por_extenso(data_obj):
    if not data_obj:
        return ""
    return f"{data_obj.day} de {MESES_PT[data_obj.month]} de {data_obj.year}"

def preencher_tabela_docx_xml(doc_obj, lista_sessoes):
    """
    Localiza a tabela de atendimentos no XML (inclusive se estiver dentro de controles de conteúdo w:sdt)
    e preenche as linhas clonando a formatação da linha molde.
    """
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    tabela_alvo = None

    for tbl_el in doc_obj._element.body.findall('.//w:tbl', ns):
        rows = tbl_el.findall('w:tr', ns)
        if len(rows) >= 2:
            texto_cabecalho = "".join(rows[0].itertext()).upper()
            if "DATA" in texto_cabecalho and "HORÁRIO" in texto_cabecalho:
                tabela_alvo = tbl_el
                break

    if tabela_alvo is None or not lista_sessoes:
        return

    rows = tabela_alvo.findall('w:tr', ns)
    linha_molde = rows[1]

    # Limpa qualquer conteúdo residual da linha molde antes de clonar
    for tc in linha_molde.findall('w:tc', ns):
        p_list = tc.findall('w:p', ns)
        for p_extra in p_list[1:]:
            tc.remove(p_extra)
        if p_list:
            for r_el in p_list[0].findall('w:r', ns):
                p_list[0].remove(r_el)

    linhas_adicionadas = max(0, len(lista_sessoes) - 1)
    for _ in range(linhas_adicionadas):
        nova_linha = deepcopy(linha_molde)
        tabela_alvo.append(nova_linha)

    todas_linhas = tabela_alvo.findall('w:tr', ns)
    for idx, sessao in enumerate(lista_sessoes):
        linha_atual = todas_linhas[idx + 1]
        celulas = linha_atual.findall('w:tc', ns)
        valores_linha = [sessao['data'], sessao['horario'], ""]

        for col_idx, val_texto in enumerate(valores_linha):
            if col_idx < len(celulas):
                tc = celulas[col_idx]
                p_el = tc.find('w:p', ns)
                if p_el is None:
                    p_el = docx.oxml.OxmlElement('w:p')
                    tc.append(p_el)
                r_el = docx.oxml.OxmlElement('w:r')
                t_el = docx.oxml.OxmlElement('w:t')
                t_el.text = val_texto
                r_el.append(t_el)
                p_el.append(r_el)

def gerar_workbook_horarios_separados(
    wb_modelo, especialidades_encontradas, profissionais, grade_horarios,
    ano, mes, feriados_br, paciente, cartao, senha_digitada, dados_unidade_atual,
    forcar_horas_redondas=False
):
    """
    Motor compartilhado por Unimed Vitória (Clínica / Responsáveis) e Unimed CNU.
    """
    aba_modelo_original = wb_modelo.worksheets[0]

    imagens_cache = []
    if hasattr(aba_modelo_original, '_images') and aba_modelo_original._images:
        for img in aba_modelo_original._images:
            try:
                imagens_cache.append(img._data())
            except Exception:
                pass

    linha_inicio_dados = 17
    for r in range(1, aba_modelo_original.max_row + 1):
        cel_c = aba_modelo_original.cell(row=r, column=3).value
        if isinstance(cel_c, str) and "[DATA]" in cel_c.upper():
            linha_inicio_dados = r
            break

    linha_cabecalho = linha_inicio_dados - 1

    tem_valores = False
    for c in range(1, aba_modelo_original.max_column + 1):
        cab = aba_modelo_original.cell(row=linha_cabecalho, column=c).value
        if isinstance(cab, str) and ("VALOR" in cab.upper() or "TOTAL" in cab.upper()):
            tem_valores = True
            break

    linha_insercao_fim = None
    for r in range(linha_inicio_dados + 1, aba_modelo_original.max_row + 1):
        cel_h = aba_modelo_original.cell(row=r, column=8).value
        cel_b = aba_modelo_original.cell(row=r, column=2).value
        if isinstance(cel_h, str) and "TOTAL" in cel_h.upper():
            linha_insercao_fim = r
            break
        elif isinstance(cel_b, str) and "DECLARO" in cel_b.upper():
            val_anterior = aba_modelo_original.cell(row=r - 1, column=2).value
            linha_insercao_fim = (r - 1) if val_anterior is None else r
            break

    if linha_insercao_fim is None:
        linha_insercao_fim = 31

    capacidade_modelo = linha_insercao_fim - linha_inicio_dados
    col_limite_tabela = 10

    wb_novo = openpyxl.Workbook()
    default_sheet = wb_novo.active

    for espec in especialidades_encontradas:
        nome_profissional_completo = profissionais.get(espec.upper(), "Profissional não cadastrado")
        nome_profissional_limpo = remover_conselho(nome_profissional_completo)

        dias_dessa_espec = {}
        for item in grade_horarios:
            if item['especialidade'] == espec:
                dia_sem = item['dia_semana']
                if dia_sem not in dias_dessa_espec:
                    dias_dessa_espec[dia_sem] = []
                dias_dessa_espec[dia_sem].append(item['horario'])

        for dia_sem in dias_dessa_espec:
            if forcar_horas_redondas:
                dias_dessa_espec[dia_sem] = expandir_horarios_redondos(dias_dessa_espec[dia_sem])
            else:
                dias_dessa_espec[dia_sem] = unificar_horarios_seguidos(dias_dessa_espec[dia_sem], retornar_tuplas=True)

        datas_mes = []
        data_atual = date(ano, mes, 1)
        while data_atual.month == mes:
            if data_atual.weekday() in dias_dessa_espec:
                if data_atual.weekday() in [5, 6] or data_atual in feriados_br:
                    data_atual += timedelta(days=1)
                    continue

                for hora_ini, hora_fim in dias_dessa_espec[data_atual.weekday()]:
                    datas_mes.append({
                        "Data": data_atual.strftime("%d/%m/%Y"),
                        "Hora_Inicio": hora_ini,
                        "Hora_Fim": hora_fim,
                        "Profissional": nome_profissional_limpo
                    })
            data_atual += timedelta(days=1)

        nome_aba = limpar_nome_arquivo(espec)[:30] or "Terapia"
        
        aba_pronta = clonar_aba_com_estilo(
            wb_modelo, wb_novo, nome_aba, 
            imagens_cache=imagens_cache
        )

        processar_placeholders_tabela_horarios_separados(
            aba_pronta, paciente, espec, nome_profissional_limpo, 
            cartao, senha_digitada, dados_unidade_atual, mes
        )

        # Ajusta automaticamente a largura da coluna G (NOME DO PROFISSIONAL) conforme o tamanho do nome
        largura_original_g = aba_modelo_original.column_dimensions['G'].width or 25
        texto_cabecalho_g = str(aba_modelo_original.cell(row=linha_cabecalho, column=7).value or "NOME DO PROFISSIONAL")
        largura_necessaria_g = max(len(nome_profissional_limpo), len(texto_cabecalho_g)) * 1.15 + 4
        aba_pronta.column_dimensions['G'].width = max(largura_original_g, largura_necessaria_g)

        linhas_extras = max(0, len(datas_mes) - capacidade_modelo)
        if linhas_extras > 0:
            mesclagens_inferiores = []
            for rng in list(aba_pronta.merged_cells.ranges):
                if rng.min_row >= linha_insercao_fim:
                    mesclagens_inferiores.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
                    aba_pronta.unmerge_cells(str(rng))

            max_row_antes = aba_pronta.max_row
            alturas_inferiores = {
                r: aba_modelo_original.row_dimensions[r].height
                for r in range(linha_insercao_fim, max_row_antes + 1)
            }

            aba_pronta.insert_rows(linha_insercao_fim, amount=linhas_extras)

            for min_r, min_c, max_r, max_c in mesclagens_inferiores:
                aba_pronta.merge_cells(
                    start_row=min_r + linhas_extras, start_column=min_c,
                    end_row=max_r + linhas_extras, end_column=max_c
                )

            altura_linha_dados = aba_modelo_original.row_dimensions[linha_inicio_dados].height or 15.75
            for r_dados in range(linha_inicio_dados, linha_insercao_fim + linhas_extras):
                aba_pronta.row_dimensions[r_dados].height = altura_linha_dados

            for r_antiga, alt in alturas_inferiores.items():
                aba_pronta.row_dimensions[r_antiga + linhas_extras].height = alt

        nova_linha_fim_tabela = linha_insercao_fim + linhas_extras

        estilos_colunas = {col: aba_modelo_original.cell(row=linha_inicio_dados, column=col) for col in range(2, col_limite_tabela)}
        local_padrao = aba_modelo_original.cell(row=linha_inicio_dados, column=4).value or "CLÍNICA "
        valor_padrao = aba_modelo_original.cell(row=linha_inicio_dados, column=8).value if tem_valores else None

        for idx, registro in enumerate(datas_mes):
            linha_atual = linha_inicio_dados + idx

            escrever_celula_segura(aba_pronta, linha_atual, 2, float(idx + 1))             # Coluna B: ITEM
            escrever_celula_segura(aba_pronta, linha_atual, 3, registro["Data"])          # Coluna C: [Data]
            escrever_celula_segura(aba_pronta, linha_atual, 4, local_padrao)              # Coluna D: Local
            escrever_celula_segura(aba_pronta, linha_atual, 5, registro["Hora_Inicio"])   # Coluna E: [Hora_Inicio]
            escrever_celula_segura(aba_pronta, linha_atual, 6, registro["Hora_Fim"])      # Coluna F: [Hora_Fim]
            escrever_celula_segura(aba_pronta, linha_atual, 7, registro["Profissional"])  # Coluna G: [Profissional]
            
            if tem_valores:
                if valor_padrao is not None:
                    escrever_celula_segura(aba_pronta, linha_atual, 8, valor_padrao)
                escrever_celula_segura(aba_pronta, linha_atual, 9, f"=H{linha_atual}")

            for col in range(2, col_limite_tabela):
                celula_atual = aba_pronta.cell(row=linha_atual, column=col)
                if not isinstance(celula_atual, MergedCell):
                    copiar_estilos_celula(estilos_colunas[col], celula_atual)

        if tem_valores:
            escrever_celula_segura(
                aba_pronta, nova_linha_fim_tabela, 9,
                f"=SUM(I{linha_inicio_dados}:I{nova_linha_fim_tabela - 1})"
            )

        for r in range(linha_inicio_dados + len(datas_mes), nova_linha_fim_tabela):
            for col in range(3, 8):
                celula_vazia = aba_pronta.cell(row=r, column=col)
                if not isinstance(celula_vazia, MergedCell) and isinstance(celula_vazia.value, str):
                    if any(tag in celula_vazia.value.upper() for tag in ["[DATA]", "[HORA_INICIO]", "[HORA_FIM]", "[PROFISSIONAL]"]):
                        celula_vazia.value = ""

    if default_sheet in wb_novo.worksheets and len(wb_novo.worksheets) > 1:
        wb_novo.remove(default_sheet)
    wb_novo.active = 0

    buffer = io.BytesIO()
    wb_novo.save(buffer)
    buffer.seek(0)
    return buffer


# ==========================================
# INTERFACE GRÁFICA STREAMLIT
# ==========================================

st.set_page_config(page_title="Gerador de Listas de Presença", layout="centered")

col_titulo, col_logo = st.columns([9, 1])
with col_titulo:
    st.title("Gerador de Listas de Presença")
with col_logo:
    if os.path.exists(ARQUIVO_LOGO):
        st.write("")
        st.write("")
        st.image(ARQUIVO_LOGO, width=100) 

tem_tuss_local = os.path.exists(ARQUIVO_TUSS_PADRAO)
unidades_dict = carregar_unidades()

col_unidade, col_plano = st.columns(2)

with col_unidade:
    if unidades_dict:
        unidade_selecionada = st.selectbox(
            "Selecione a Unidade:",
            options=list(unidades_dict.keys()),
            index=0
        )
        dados_unidade_atual = unidades_dict[unidade_selecionada]
    else:
        st.warning(f"⚠️ '{ARQUIVO_UNIDADES}' não encontrado ou inválido.")
        unidade_selecionada = ""
        dados_unidade_atual = {}

with col_plano:
    tipo_plano = st.selectbox(
        "Selecione o Plano de Saúde:", 
        options=["Unimed Brasil", "Unimed Vitória", "Unimed CNU", "Leve Saúde (Em breve)", "Assim Saúde (Em breve)", "Despertare"],
        index=0
    )

# Identificação da Rota
is_docx_plan = "Despertare" in tipo_plano
is_unimed_vitoria = "Unimed Vitória" in tipo_plano
is_unimed_cnu = "Unimed CNU" in tipo_plano

if is_docx_plan:
    tem_modelo_local = os.path.exists(MODELO_DESPERTARE_NOME)
    tipo_arquivo_permitido = ["docx"]
    nome_modelo_alvo = MODELO_DESPERTARE_NOME
elif is_unimed_vitoria:
    tem_modelo_clinica = os.path.exists(MODELO_UNIMED_VITORIA_NOME)
    tem_modelo_resp = os.path.exists(MODELO_UNIMED_VITORIA_RESP_NOME)
    tem_modelo_local = tem_modelo_clinica and tem_modelo_resp
    tipo_arquivo_permitido = ["xlsx"]
    nome_modelo_alvo = f"{MODELO_UNIMED_VITORIA_NOME} e {MODELO_UNIMED_VITORIA_RESP_NOME}"
elif is_unimed_cnu:
    tem_modelo_local = os.path.exists(MODELO_UNIMED_CNU_NOME)
    tipo_arquivo_permitido = ["xlsx"]
    nome_modelo_alvo = MODELO_UNIMED_CNU_NOME
else:
    tem_modelo_local = os.path.exists(MODELO_PADRAO_NOME)
    tipo_arquivo_permitido = ["xlsx"]
    nome_modelo_alvo = MODELO_PADRAO_NOME

col1, col2 = st.columns(2)
mes = col1.number_input("Mês da Lista", min_value=1, max_value=12, value=datetime.now().month)
ano = col2.number_input("Ano da Lista", min_value=2020, max_value=2100, value=datetime.now().year)

usa_senha = not (is_docx_plan or is_unimed_vitoria or is_unimed_cnu)
senha_digitada = st.text_input(
    "Senha da Guia (opcional):", 
    placeholder="Digite a senha para preencher o documento" if usa_senha else "Não se aplica a este modelo"
)

st.divider()
st.subheader("Anexe os arquivos necessários")
arquivo_grade = st.file_uploader("1. Grade de Faturamento (Word - .docx)", type=["docx"])

# ==========================================
# PRÉ-LEITURA PARA CÓDIGOS TUSS E EXTRAÇÃO
# ==========================================
especialidades_pre_encontradas = []
codigos_tuss = {}

if arquivo_grade:
    try:
        doc_temp = docx.Document(arquivo_grade)
        texto_temp = []
        for table in doc_temp.tables:
            for row in table.rows:
                linha_tabela = " | ".join([cell.text.strip().replace('\n', ' ') for cell in row.cells])
                texto_temp.append(linha_tabela)

        grade_horarios_temp = []
        for linha in texto_temp:
            if re.search(PADRAO_BUSCA_HORARIO, linha, flags=re.IGNORECASE):
                partes = [p.strip() for p in linha.split('|')]
                if len(partes) >= 6:
                    for i in range(1, 6):
                        espec = partes[i]
                        if espec:
                            espec_limpa = limpar_especialidade(espec)
                            if espec_limpa:
                                grade_horarios_temp.append(espec_limpa)

        especialidades_pre_encontradas = sorted(list(set(grade_horarios_temp)))
        arquivo_grade.seek(0) 
    except Exception:
        pass

if especialidades_pre_encontradas and usa_senha:
    inserir_tuss = st.checkbox("Deseja inserir ou revisar os códigos TUSS?")
    if inserir_tuss:
        mensagem_tuss = "Digite o código TUSS correspondente."
        if tem_tuss_local:
            mensagem_tuss += " Deixe em branco para usar o padrão automático."
            
        st.write(mensagem_tuss)
        for espec in especialidades_pre_encontradas:
            codigos_tuss[espec] = st.text_input(f"[{espec}]", placeholder="Ex: 20104081")

st.divider()

arquivo_modelo = None
arquivo_modelo_vitoria_clinica = None
arquivo_modelo_vitoria_resp = None

if is_unimed_vitoria:
    if tem_modelo_local:
        st.success("✅ Os dois modelos padrão da Unimed Vitória (Clínica e Responsáveis) estão carregados.")
        with st.expander("2. Modelos Alternativos (Opcional - sobrescrever planilhas padrão)"):
            arquivo_modelo_vitoria_clinica = st.file_uploader("Modelo Clínica (.xlsx)", type=["xlsx"])
            arquivo_modelo_vitoria_resp = st.file_uploader("Modelo Responsáveis (.xlsx)", type=["xlsx"])
    else:
        if not tem_modelo_clinica:
            st.warning(f"⚠️ Arquivo '{MODELO_UNIMED_VITORIA_NOME}' não encontrado. Anexe abaixo:")
            arquivo_modelo_vitoria_clinica = st.file_uploader("2a. Modelo Unimed Vitória - Clínica (.xlsx) [OBRIGATÓRIO]", type=["xlsx"])
        if not tem_modelo_resp:
            st.warning(f"⚠️ Arquivo '{MODELO_UNIMED_VITORIA_RESP_NOME}' não encontrado. Anexe abaixo:")
            arquivo_modelo_vitoria_resp = st.file_uploader("2b. Modelo Unimed Vitória - Responsáveis (.xlsx) [OBRIGATÓRIO]", type=["xlsx"])
else:
    if tem_modelo_local:
        st.success(f"✅ O modelo padrão da clínica já está carregado para o plano {tipo_plano}.")
        arquivo_modelo = st.file_uploader(f"2. Modelo Alternativo (Opcional - anexe se quiser sobrescrever o {tipo_arquivo_permitido[0]})", type=tipo_arquivo_permitido)
    else:
        st.warning(f"⚠️ O arquivo '{nome_modelo_alvo}' não foi encontrado. Por favor, anexe o modelo manualmente.")
        arquivo_modelo = st.file_uploader(f"2. Modelo da Planilha Padrão ({tipo_arquivo_permitido[0]}) [OBRIGATÓRIO]", type=tipo_arquivo_permitido)


# ==========================================
# MOTOR DE GERAÇÃO (Lógica Unificada)
# ==========================================

if st.button("Gerar Lista de Presença", type="primary"):
    st.session_state.pop("arquivos_gerados", None)

    modelos_vitoria_ok = (
        (tem_modelo_clinica or arquivo_modelo_vitoria_clinica is not None) and
        (tem_modelo_resp or arquivo_modelo_vitoria_resp is not None)
    ) if is_unimed_vitoria else True

    if not arquivo_grade:
        st.error("Por favor, faça o upload da Grade (Word) antes de continuar.")
    elif is_unimed_vitoria and not modelos_vitoria_ok:
        st.error("Por favor, anexe os dois modelos da Unimed Vitória (Clínica e Responsáveis) antes de continuar.")
    elif not is_unimed_vitoria and not tem_modelo_local and not arquivo_modelo:
        st.error(f"Por favor, faça o upload do Modelo ({tipo_arquivo_permitido[0]}) antes de continuar.")
    else:
        with st.spinner('Lendo dados e gerando listas...'):
            try:
                feriados_br = holidays.Brazil(years=ano)
                
                # Leitura da Grade (Idêntica para todos os métodos)
                doc = docx.Document(arquivo_grade)
                texto_completo = []
                for p in doc.paragraphs:
                    if p.text.strip(): texto_completo.append(p.text.strip())
                for table in doc.tables:
                    for row in table.rows:
                        linha_tabela = " | ".join([cell.text.strip().replace('\n', ' ') for cell in row.cells])
                        texto_completo.append(linha_tabela)

                paciente_cru = texto_completo[0]
                paciente_cru = re.sub(r'^paciente\s*:\s*', '', paciente_cru, flags=re.IGNORECASE)
                paciente_cru = re.sub(r'^paciente\s+', '', paciente_cru, flags=re.IGNORECASE)
                paciente = limpar_nome_arquivo(paciente_cru)

                cartao = ""
                padrao_cartao = re.compile(r'\b(cart(?:ã|a)o|carteirinha|cod(?:igo)?\s*do?\s*cart(?:ã|a)o|n(?:u|o|º)?\s*da?\s*carteirinha)\s*[:-]?\s*(.*)', re.IGNORECASE)
                for linha in texto_completo:
                    match_cartao = padrao_cartao.search(linha)
                    if match_cartao:
                        cartao = match_cartao.group(2).strip()
                        break

                profissionais = {}
                capturando_prof = False
                for linha in texto_completo:
                    if "PROFISSIONAIS" in linha.upper():
                        capturando_prof = True
                        continue
                    if capturando_prof and linha:
                        partes = linha.split(' ', 1)
                        if len(partes) == 2:
                            espec_chave = limpar_especialidade(partes[0].strip())
                            profissionais[espec_chave.upper()] = partes[1].strip()

                grade_horarios = []
                for linha in texto_completo:
                    if re.search(PADRAO_BUSCA_HORARIO, linha, flags=re.IGNORECASE):
                        partes = [p.strip() for p in linha.split('|')]
                        if len(partes) >= 6:
                            horario = partes[0]
                            for i in range(1, 6):
                                espec = partes[i]
                                if espec:
                                    espec_limpa = limpar_especialidade(espec)
                                    if espec_limpa:
                                        grade_horarios.append({'dia_semana': i - 1, 'horario': horario, 'especialidade': espec_limpa})

                especialidades_encontradas = sorted(list(set([item['especialidade'] for item in grade_horarios])))
                
                if not especialidades_encontradas:
                    st.error("Nenhuma especialidade compatível encontrada na grade.")
                    st.stop()


                # ==========================================
                # ROTA 1: GERAÇÃO DOCX (DESPERTARE)
                # ==========================================
                if is_docx_plan:
                    bytes_brutos_modelo = arquivo_modelo.getvalue() if arquivo_modelo else open(MODELO_DESPERTARE_NOME, "rb").read()
                    
                    sessoes_por_especialidade = {}
                    todas_as_datas_encontradas = []

                    for espec in especialidades_encontradas:
                        dias_dessa_espec = {}
                        for item in grade_horarios:
                            if item['especialidade'] == espec:
                                dia_sem = item['dia_semana']
                                if dia_sem not in dias_dessa_espec:
                                    dias_dessa_espec[dia_sem] = []
                                dias_dessa_espec[dia_sem].append(item['horario'])

                        for dia_sem in dias_dessa_espec:
                            dias_dessa_espec[dia_sem] = unificar_horarios_seguidos(dias_dessa_espec[dia_sem])

                        lista_sessoes = []
                        data_atual = date(ano, mes, 1)
                        while data_atual.month == mes:
                            if data_atual.weekday() in dias_dessa_espec:
                                if data_atual.weekday() in [5, 6] or data_atual in feriados_br:
                                    data_atual += timedelta(days=1)
                                    continue
                                for horario_sessao in dias_dessa_espec[data_atual.weekday()]:
                                    lista_sessoes.append({
                                        "data_obj": data_atual,
                                        "data": data_atual.strftime("%d/%m/%Y"),
                                        "horario": horario_sessao
                                    })
                                    todas_as_datas_encontradas.append(data_atual)
                            data_atual += timedelta(days=1)

                        sessoes_por_especialidade[espec] = lista_sessoes

                    primeira_data_global_obj = min(todas_as_datas_encontradas) if todas_as_datas_encontradas else None
                    primeira_data_global_extenso = data_por_extenso(primeira_data_global_obj)

                    buffers_gerados = []

                    for espec in especialidades_encontradas:
                        nome_profissional_completo = profissionais.get(espec.upper(), "Profissional não cadastrado")
                        lista_sessoes = sessoes_por_especialidade[espec]

                        doc_temp = docx.Document(io.BytesIO(bytes_brutos_modelo))
                        preencher_tabela_docx_xml(doc_temp, lista_sessoes)

                        buffer_tabela = io.BytesIO()
                        doc_temp.save(buffer_tabela)
                        buffer_tabela.seek(0)

                        doc_final = DocxTemplate(buffer_tabela)
                        contexto = {
                            "paciente": paciente,
                            "cpf": "Não consta na grade",
                            "nascimento": "Não consta na grade",
                            "especialidade": espec,
                            "quantidade": len(lista_sessoes),
                            "primeira_data": primeira_data_global_extenso,
                            "profissional": nome_profissional_completo,
                            "UNIDADE": dados_unidade_atual.get("UNIDADE", ""),
                            "CNPJ": dados_unidade_atual.get("CNPJ", ""),
                            "PRESTADOR": dados_unidade_atual.get("PRESTADOR", ""),
                            "ENDERECO": dados_unidade_atual.get("ENDERECO", dados_unidade_atual.get("ENDEREÇO", ""))
                        }
                        doc_final.render(contexto)

                        buffer_pos_render = io.BytesIO()
                        doc_final.save(buffer_pos_render)
                        buffer_pos_render.seek(0)

                        doc_limpo = docx.Document(buffer_pos_render)

                        # Remove parágrafos vazios extras entre a tabela e a assinatura do profissional
                        # para compensar o crescimento da tabela e evitar quebra de página indesejada
                        idx_inicio_espaco = -1
                        idx_assinatura = -1

                        for idx, p in enumerate(doc_limpo.paragraphs):
                            if "LOCAL DE ATENDIMENTO" in p.text.upper():
                                idx_inicio_espaco = idx
                            if "ASSINATURA DO PROFISSIONAL" in p.text.upper() and idx_assinatura == -1:
                                idx_assinatura = idx

                        if idx_inicio_espaco != -1 and idx_assinatura != -1 and idx_assinatura > idx_inicio_espaco:
                            paragrafos_vazios_intervalo = [
                                doc_limpo.paragraphs[idx]
                                for idx in range(idx_inicio_espaco + 1, idx_assinatura)
                                if not doc_limpo.paragraphs[idx].text.strip()
                            ]

                            # Cada sessão extra além da 1ª ocupa ~1 parágrafo de altura; mantém sempre pelo menos 2 de respiro
                            remover_qtd = min(max(0, len(paragrafos_vazios_intervalo) - 2), max(0, len(lista_sessoes) - 1))
                            for i in range(remover_qtd):
                                p_remover = paragrafos_vazios_intervalo[i]
                                try:
                                    p_remover._element.getparent().remove(p_remover._element)
                                except Exception:
                                    pass

                        buffer_memoria = io.BytesIO()
                        doc_limpo.save(buffer_memoria)
                        buffer_memoria.seek(0)
                        buffers_gerados.append(buffer_memoria)

                    if buffers_gerados:
                        master_doc = docx.Document(buffers_gerados[0])
                        composer = Composer(master_doc)

                        for buffer_extra in buffers_gerados[1:]:
                            master_doc.add_page_break()
                            doc_adicional = docx.Document(buffer_extra)
                            composer.append(doc_adicional)

                        buffer_final = io.BytesIO()
                        composer.save(buffer_final)
                        buffer_final.seek(0)

                        st.session_state["arquivos_gerados"] = [
                            {
                                "label": "⬇️ Baixar Lista Pronta (Word)",
                                "data": buffer_final.getvalue(),
                                "file_name": f"{paciente} Listas Despertare.docx",
                                "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                            }
                        ]


                # ==========================================
                # ROTA 2: GERAÇÃO EXCEL - UNIMED VITÓRIA (DUPLA)
                # ==========================================
                elif is_unimed_vitoria:
                    wb_modelo_clinica = openpyxl.load_workbook(
                        arquivo_modelo_vitoria_clinica if arquivo_modelo_vitoria_clinica is not None else MODELO_UNIMED_VITORIA_NOME,
                        data_only=False
                    )
                    wb_modelo_resp = openpyxl.load_workbook(
                        arquivo_modelo_vitoria_resp if arquivo_modelo_vitoria_resp is not None else MODELO_UNIMED_VITORIA_RESP_NOME,
                        data_only=False
                    )

                    buffer_clinica = gerar_workbook_horarios_separados(
                        wb_modelo_clinica, especialidades_encontradas, profissionais, grade_horarios,
                        ano, mes, feriados_br, paciente, cartao, senha_digitada, dados_unidade_atual,
                        forcar_horas_redondas=True
                    )

                    buffer_resp = gerar_workbook_horarios_separados(
                        wb_modelo_resp, especialidades_encontradas, profissionais, grade_horarios,
                        ano, mes, feriados_br, paciente, cartao, senha_digitada, dados_unidade_atual,
                        forcar_horas_redondas=True
                    )

                    st.session_state["arquivos_gerados"] = [
                        {
                            "label": "⬇️ Baixar Lista Clínica (Com Valores)",
                            "data": buffer_clinica.getvalue(),
                            "file_name": f"{paciente} Listas Unimed Vitoria (Clinica).xlsx",
                            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        },
                        {
                            "label": "⬇️ Baixar Lista Responsáveis (Sem Valores)",
                            "data": buffer_resp.getvalue(),
                            "file_name": f"{paciente} Listas Unimed Vitoria (Responsaveis).xlsx",
                            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        }
                    ]


                # ==========================================
                # ROTA 3: GERAÇÃO EXCEL - UNIMED CNU
                # ==========================================
                elif is_unimed_cnu:
                    wb_modelo_cnu = openpyxl.load_workbook(
                        arquivo_modelo if arquivo_modelo is not None else MODELO_UNIMED_CNU_NOME,
                        data_only=False
                    )

                    buffer_cnu = gerar_workbook_horarios_separados(
                        wb_modelo_cnu, especialidades_encontradas, profissionais, grade_horarios,
                        ano, mes, feriados_br, paciente, cartao, senha_digitada, dados_unidade_atual,
                        forcar_horas_redondas=False
                    )

                    st.session_state["arquivos_gerados"] = [
                        {
                            "label": "⬇️ Baixar Lista Pronta (Unimed CNU)",
                            "data": buffer_cnu.getvalue(),
                            "file_name": f"{paciente} Listas Unimed CNU.xlsx",
                            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        }
                    ]


                # ==========================================
                # ROTA 4: GERAÇÃO EXCEL - UNIMED BRASIL
                # ==========================================
                else:
                    tuss_padrao_dit = carregar_tuss_padrao()
                    
                    if arquivo_modelo is not None:
                        wb_modelo = openpyxl.load_workbook(arquivo_modelo, data_only=False)
                    else:
                        wb_modelo = openpyxl.load_workbook(MODELO_PADRAO_NOME, data_only=False)
                    
                    aba_modelo_original = wb_modelo.worksheets[0]

                    imagens_cache = []
                    if hasattr(aba_modelo_original, '_images') and aba_modelo_original._images:
                        for img in aba_modelo_original._images:
                            try:
                                imagens_cache.append(img._data())
                            except: pass

                    linha_inicio_dados = 9
                    for r in range(1, aba_modelo_original.max_row + 1):
                        cel_valor = aba_modelo_original.cell(row=r, column=1).value
                        if isinstance(cel_valor, str) and (cel_valor.strip() == '[]' or cel_valor.strip().lower() == 'x'):
                            linha_inicio_dados = r
                            break

                    wb_novo = openpyxl.Workbook()
                    default_sheet = wb_novo.active

                    for espec in especialidades_encontradas:
                        nome_profissional_completo = profissionais.get(espec.upper(), "Profissional não cadastrado")
                        nome_profissional_cabecalho = remover_conselho(nome_profissional_completo)

                        dias_dessa_espec = {}
                        for item in grade_horarios:
                            if item['especialidade'] == espec:
                                dia_sem = item['dia_semana']
                                if dia_sem not in dias_dessa_espec:
                                    dias_dessa_espec[dia_sem] = []
                                dias_dessa_espec[dia_sem].append(item['horario'])

                        for dia_sem in dias_dessa_espec:
                            dias_dessa_espec[dia_sem] = unificar_horarios_seguidos(dias_dessa_espec[dia_sem])

                        codigo_digitado = codigos_tuss.get(espec, "").strip()
                        codigo_final = codigo_digitado if codigo_digitado else tuss_padrao_dit.get(espec.upper(), "")

                        datas_mes = []
                        data_atual = date(ano, mes, 1)
                        while data_atual.month == mes:
                            if data_atual.weekday() in dias_dessa_espec:
                                if data_atual.weekday() in [5, 6] or data_atual in feriados_br:
                                    data_atual += timedelta(days=1)
                                    continue

                                for horario_sessao in dias_dessa_espec[data_atual.weekday()]:
                                    datas_mes.append({
                                        "Data": data_atual.strftime("%d/%m/%Y"),
                                        "Horário": horario_sessao,
                                        "Código TUSS": codigo_final,
                                        "Profissional": nome_profissional_completo,
                                        "Assinatura": ""
                                    })
                            data_atual += timedelta(days=1)

                        nome_aba = limpar_nome_arquivo(espec)[:30] or "Terapia"
                        limite_preenchido = linha_inicio_dados + len(datas_mes)
                        
                        aba_pronta = clonar_aba_com_estilo(
                            wb_modelo, wb_novo, nome_aba, 
                            imagens_cache=imagens_cache, 
                            nova_posicao_imagem=f"E{limite_preenchido + 1}"
                        )

                        processar_placeholders_e_limpar_x(
                            aba_pronta, paciente, espec, nome_profissional_cabecalho, 
                            cartao, senha_digitada, dados_unidade_atual, mes, linha_inicio_dados
                        )

                        estilos_colunas = {col: aba_modelo_original.cell(row=linha_inicio_dados, column=col) for col in range(1, 6)}

                        for idx, registro in enumerate(datas_mes):
                            linha_atual = linha_inicio_dados + idx
                            escrever_celula_segura(aba_pronta, linha_atual, 1, registro["Data"])
                            escrever_celula_segura(aba_pronta, linha_atual, 2, registro["Horário"])
                            escrever_celula_segura(aba_pronta, linha_atual, 3, registro["Código TUSS"])
                            escrever_celula_segura(aba_pronta, linha_atual, 4, registro["Profissional"])
                            escrever_celula_segura(aba_pronta, linha_atual, 5, registro["Assinatura"])

                            for col in range(1, 6):
                                celula_atual = aba_pronta.cell(row=linha_atual, column=col)
                                if not isinstance(celula_atual, MergedCell):
                                    copiar_estilos_celula(estilos_colunas[col], celula_atual)

                        for r in range(limite_preenchido, aba_pronta.max_row + 1):
                            for col in range(1, 6):
                                celula_extrapolada = aba_pronta.cell(row=r, column=col)
                                if not isinstance(celula_extrapolada, MergedCell):
                                    if celula_extrapolada.value in [None, "", "x", "[]"]:
                                        celula_extrapolada.value = ""
                                        limpar_style_celula(celula_extrapolada)

                    if default_sheet in wb_novo.worksheets and len(wb_novo.worksheets) > 1:
                        wb_novo.remove(default_sheet)
                    wb_novo.active = 0

                    buffer = io.BytesIO()
                    wb_novo.save(buffer)
                    buffer.seek(0)
                    
                    st.session_state["arquivos_gerados"] = [
                        {
                            "label": "⬇️ Baixar Lista Pronta (Excel)",
                            "data": buffer.getvalue(),
                            "file_name": f"{paciente} Listas de Presenca.xlsx",
                            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        }
                    ]

            except Exception as e:
                st.error(f"Ocorreu um erro ao processar os arquivos: {e}")

# ==========================================
# EXIBIÇÃO PERSISTENTE DOS BOTÕES DE DOWNLOAD
# ==========================================
if "arquivos_gerados" in st.session_state and st.session_state["arquivos_gerados"]:
    arquivos = st.session_state["arquivos_gerados"]
    st.success("Listas geradas com sucesso!")
    
    if len(arquivos) == 2:
        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            st.download_button(
                label=arquivos[0]["label"],
                data=arquivos[0]["data"],
                file_name=arquivos[0]["file_name"],
                mime=arquivos[0]["mime"],
                type="primary",
                use_container_width=True
            )
        with col_dl2:
            st.download_button(
                label=arquivos[1]["label"],
                data=arquivos[1]["data"],
                file_name=arquivos[1]["file_name"],
                mime=arquivos[1]["mime"],
                type="secondary",
                use_container_width=True
            )
    else:
        arq = arquivos[0]
        st.download_button(
            label=arq["label"],
            data=arq["data"],
            file_name=arq["file_name"],
            mime=arq["mime"],
            type="primary"
        )
