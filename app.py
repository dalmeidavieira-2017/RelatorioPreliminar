import streamlit as st
import pandas as pd
import os
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from datetime import datetime
from dateutil.relativedelta import relativedelta
from fpdf import FPDF
import io
import re
import base64

def fig_to_html(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight', dpi=100)
    data = base64.b64encode(buf.getbuffer()).decode("ascii")
    return f'<div style="text-align:center;"><img src="data:image/png;base64,{data}" style="width:100%; max-width:800px;"/></div>'

# --- 1. CONFIGURAÇÃO E TRATAMENTO DE DADOS ---
st.set_page_config(page_title="Relatório Preliminar MPGO", layout="wide")

# Limites Fixos para o Ciclo de Correição
LIC2_F = 65.72
MEDIA_J_F = 94.24

def limpar_texto(t):
    if not isinstance(t, str): return str(t)
    t = t.strip()
    try: t = t.encode('latin-1').decode('utf-8')
    except: pass
    
    # --- INCLUSÃO: Substituição de 1A, 2A por 1ª, 2ª ---
    t = re.sub(r'(\d+)[Aa]\b', r'\1ª', t)
    # --------------------------------------------------

    substituicoes = {'—': '-', '–': '-', '•': '-', '“': "'", '°': 'o.', '”': "'", '"': "'", '…': '...', 'º': 'o.', 'ª': 'a.', '’': "'"}
    
    # --- AJUSTE: Permitir símbolos ordinais e de grau ---
    if 'ª' in substituicoes: substituicoes.pop('ª', None)
    if 'º' in substituicoes: substituicoes.pop('º', None)
    if '°' in substituicoes: substituicoes.pop('°', None)
    # --------------------------------------------------
    
    for k, v in substituicoes.items(): t = t.replace(k, v)
    return t.encode('latin-1', 'ignore').decode('latin-1').strip()

def carregar_dados(caminho, sep=','):
    if not os.path.exists(caminho):
        nome_base = os.path.basename(caminho).split('.')[0].lower()
        for f in os.listdir('.'):
            if nome_base in f.lower():
                caminho = f
                break
    if not os.path.exists(caminho): return None
    try:
        if caminho.endswith('.xlsx'):
            df = pd.read_excel(caminho)
        else:
            try:
                df = pd.read_csv(caminho, sep=sep, encoding='utf-8')
            except:
                df = pd.read_csv(caminho, sep=sep, encoding='latin-1')
        df.columns = [limpar_texto(c) for c in df.columns]
        return df.applymap(lambda x: limpar_texto(x) if isinstance(x, str) else x)
    except: return None

def calcular_meses(inicio, fim):
    delta = relativedelta(fim, inicio)
    return f"{delta.years * 12 + delta.months} Meses"

def converter_valor(val):
    try:
        if pd.isna(val) or str(val).strip() in ('-', ''): return 0.0
        if isinstance(val, (int, float)): return float(val)
        val = str(val).replace('%', '').replace(',', '.').strip()
        return float(val) if val else 0.0
    except: return 0.0

def get_ponto_color(taxa):
    if taxa >= 99: return 'blue'
    elif taxa >= 94.24: return 'darkgreen'
    elif taxa >= 85: return '#90EE90' 
    elif taxa >= 75: return 'yellow'
    elif taxa >= 65: return 'orange'
    else: return 'red'

def adicionar_tabela_pdf(pdf, df, col_classe, titulo):
    pdf.ln(5)
    pdf.set_x(10)
    pdf.set_font("Arial", "B", 13)
    pdf.cell(0, 8, limpar_texto(titulo), ln=1, align="L")
    
    pdf.set_fill_color(200, 200, 200)
    pdf.set_font("Arial", "B", 11)
    pdf.cell(45, 7, "Número", border=1, fill=True, align="C")
    pdf.cell(115, 7, "Classe", border=1, fill=True, align="C")
    pdf.cell(30, 7, "Tempo (Dias)", border=1, fill=True, ln=1, align="C")
    
    pdf.set_font("Arial", "", 9)
    for _, row in df.iterrows():
        if pdf.get_y() > 270:
            pdf.add_page()
            pdf.set_fill_color(200, 200, 200)
            pdf.set_font("Arial", "B", 11)
            pdf.cell(45, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(115, 7, "Classe", border=1, fill=True, align="C")
            pdf.cell(30, 7, "Tempo (Dias)", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            
        num = str(row['nr_objeto_tramitacao'])
        classe = str(row[col_classe])
        tempo = str(row['Tempo'])
        
        if len(classe) > 75: classe = classe[:72] + "..."  # type: ignore
        
        pdf.cell(45, 6, limpar_texto(num), border=1, align="C")
        pdf.cell(115, 6, limpar_texto(classe), border=1)
        pdf.cell(30, 6, limpar_texto(tempo), border=1, ln=1, align="C")

# --- 2. MOTOR DE GERAÇÃO DE PDF ---
class RelatorioMP(FPDF):
    def header(self):
        if os.path.exists("Logo_MPGO_CORREGEDORIA.png"):
            # Definimos a largura desejada aqui primeiro
            largura_logo = 80 
            
            # Agora o Python sabe o que é 'largura_logo'
            posicao_x = (self.w - largura_logo) / 2
            
            self.image("Logo_MPGO_CORREGEDORIA.png", x=posicao_x, y=5, w=largura_logo)
        
        self.set_y(50)

    def secao(self, titulo):
        self.set_fill_color(179, 179, 179) 
        self.set_font("Arial", "B", 13)
        self.set_x(10)
        self.cell(0, 8, limpar_texto(titulo), border=1, ln=1, align="C", fill=True)

    def linha_simetrica(self, label, valor, is_subtitulo=False):
        w_quadro = 95
        self.set_font("Arial", "B", 11)
        lines_label = self.multi_cell(w_quadro, 5, limpar_texto(label), split_only=True)
        lines_valor = self.multi_cell(w_quadro, 5, limpar_texto(str(valor)), split_only=True)
        h = max(len(lines_label), len(lines_valor), 2) * 5
        x, y = self.get_x(), self.get_y()
        if y + h > 270: self.add_page(); y = self.get_y()
        self.set_fill_color(245, 245, 245)
        self.multi_cell(w_quadro, h/len(lines_label) if len(lines_label)>0 else 5, limpar_texto(label), border=1, fill=True, align="C")
        self.set_xy(x + w_quadro, y); self.set_font("Arial", "", 11)
        self.multi_cell(w_quadro, h/len(lines_valor) if len(lines_valor)>0 else 5, "" if is_subtitulo else limpar_texto(str(valor)), border=1, align="L")
        self.set_x(10)

# --- 3. CARREGAMENTO DOS ARQUIVOS ---
st.sidebar.header("📌 Seleção da Comarca")
arquivos_form = [f for f in os.listdir('.') if f.startswith('Formulário Prévio de Correição - Comarca de') and f.endswith('.csv')]
comarcas_disponiveis = [f.replace('Formulário Prévio de Correição - Comarca de ', '').replace('.csv', '') for f in arquivos_form]

if comarcas_disponiveis:
    comarca_selecionada = st.sidebar.selectbox("Selecione a Comarca:", sorted(comarcas_disponiveis))
    arquivo_form = f'Formulário Prévio de Correição - Comarca de {comarca_selecionada}.csv'
else:
    st.sidebar.warning("Nenhum Formulário Prévio de Correição encontrado na pasta.")
    st.stop()

df_form = carregar_dados(arquivo_form)
df_meta = carregar_dados('base_lotacoes_dg_relatorio_preliminar.csv', sep=';')
df_atua = carregar_dados('LOCAL_ATUACAO.csv')
df_55   = carregar_dados('EXTRAI_55.csv')
df_disp_ini = carregar_dados('DADOS_GERAIS_CGMP_INICIO.xlsx')
df_disp_fim = carregar_dados('DADOS_GERAIS_CGMP.xlsx')
df_fj   = carregar_dados('FORA_JUD.xlsx')
df_fe   = carregar_dados('FORA_EXTRA.xlsx')
df_613  = carregar_dados('EXTRAI_613.csv')
df_614  = carregar_dados('EXTRAI_614.csv')
df_615  = carregar_dados('EXTRAI_615.csv')
df_621  = carregar_dados('EXTRAI_621.csv')
df_622  = carregar_dados('EXTRAI_622.csv')
df_623  = carregar_dados('EXTRAI_623.csv')
df_65   = carregar_dados('IC_PIC_3_ANOS_Base_Final.csv', sep=';')
df_visitas = carregar_dados('VISITAS_INSPECOES_CORREICAO.xlsx')

if df_form is not None:
    st.sidebar.header("📌 Parâmetros")
    col_nome = next(c for c in df_form.columns if "01 - Nome" in c)
    col_unid = next(c for c in df_form.columns if "03 - Promotoria" in c)
    p_sel = st.sidebar.selectbox("Membro:", sorted(df_form[col_nome].unique()))
    u_sel = st.sidebar.selectbox("Unidade:", df_form[df_form[col_nome] == p_sel][col_unid].unique())
    dados_f = df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)].iloc[0]

    edital_num = st.sidebar.text_input("Nº Edital Correição:", "001/2025")
    edital_data = st.sidebar.date_input("Data do Edital:", datetime(2025, 8, 8), format="DD/MM/YYYY")
    
    d1_i = st.sidebar.date_input("1.1 Início PJ", datetime(2022, 3, 1), format="DD/MM/YYYY")
    d1_f = st.sidebar.date_input("1.1 Fim PJ", datetime(2025, 9, 18), format="DD/MM/YYYY")
    d2_i = st.sidebar.date_input("1.2 Início Membro na PJ", datetime(2024, 8, 26), format="DD/MM/YYYY")
    d2_f = st.sidebar.date_input("1.2 Fim Membro na PJ", datetime(2025, 9, 18), format="DD/MM/YYYY")
    
    c1, c2 = st.sidebar.columns(2)
    d13 = c1.date_input("1.3 Abertura", datetime(2025, 9, 24), format="DD/MM/YYYY")
    h13 = c2.text_input("Horário Abertura:", "09:00")

    d14 = st.sidebar.date_input("1.4 Extração", datetime(2025, 9, 18), format="DD/MM/YYYY")
    cor_sel = st.sidebar.selectbox("1.5 Corregedor-Geral", ["Sergio Abinagem Serrano", "Yara Alves Ferreira e Silva"])
    
    promotores_aux_map = {
                "Carlos Alexandre Marques": "1º Promotor de Justiça Corregedor - Chefe da Secretaria",
                "Jonisy Ferreira Figueiredo": "2ª Promotora de Justiça Corregedora",
                "Fausto Campos Faquineli": "3º Promotor de Justiça Corregedor",
                "Sérgio de Sousa Costa": "4º Promotor de Justiça Corregedor",
                "Rômulo Corrêa de Paula": "5º Promotor de Justiça Corregedor"
    }
    p_aux = st.sidebar.selectbox("1.6 Promotor Auxiliar", list(promotores_aux_map.keys()))
    
    equipe = st.sidebar.multiselect("1.7 Integrantes", ["Eduardo Alves de Freitas", "Frederico Quirino de Lima", "Leonardo Alves Caixeta", "Lívia Alves Escobar Teixeira", "Patrícia Elvira Gonçalves de Castro"], default=["Eduardo Alves de Freitas", "Frederico Quirino de Lima", "Leonardo Alves Caixeta", "Lívia Alves Escobar Teixeira", "Patrícia Elvira Gonçalves de Castro"])

    def gerar_html_pdf(p_sel, u_sel, is_batch=False):
        if df_form is None: return None, None, None, None
        dados_f = df_form[(df_form[col_nome] == p_sel) & (df_form[col_unid] == u_sel)]
        if dados_f.empty: return None, None, None, None
        dados_f = dados_f.iloc[0]
        import base64
        pdf = RelatorioMP()
        graficos_b64 = {}
        pdf = RelatorioMP()

        # --- PÁGINA 1: DADOS GERAIS ---
        pdf.add_page(); pdf.set_font("Arial", "B", 14)
        pdf.multi_cell(0, 6, limpar_texto(f"RELATÓRIO PRELIMINAR DA CORREIÇÃO ORDINÁRIA NA\n{u_sel.upper()}"), align="C")
        pdf.ln(5); pdf.secao("1 - DADOS GERAIS DA CORREIÇÃO")
        pdf.linha_simetrica("1.1 Período da Correição na PJ:", f"{d1_i.strftime('%d/%m/%Y')} - {d1_f.strftime('%d/%m/%Y')} ({calcular_meses(d1_i, d1_f)})")
        pdf.linha_simetrica("1.2 Período do Membro na PJ:", f"{d2_i.strftime('%d/%m/%Y')} - {d2_f.strftime('%d/%m/%Y')} ({calcular_meses(d2_i, d2_f)})")
        pdf.linha_simetrica("1.3 Data da abertura da correição:", d13.strftime('%d/%m/%Y'))
        pdf.linha_simetrica("1.4 Data da extração dos dados:", d14.strftime('%d/%m/%Y'))
        titulo_corregedor = "1.5 Corregedor-Geral:" if cor_sel == "Sergio Abinagem Serrano" else "1.5 Corregedora-Geral Substituta:"
        pdf.linha_simetrica(titulo_corregedor, cor_sel)
        pdf.linha_simetrica("1.6 Promotor(a) Corregedor(a):", p_aux)
        pdf.linha_simetrica("1.7 Servidores integrantes:", ", ".join(equipe))
        pdf.linha_simetrica("1.8 Unidade correicionada:", u_sel)

        atrib, muni, npjs, end, cidade_pura = "Não informado", "Não informado", "1", "Não informado", ""
        if df_meta is not None:
            r_meta = df_meta[df_meta['nome_promotoria'].str.strip().str.upper() == u_sel.strip().upper()]
            if r_meta.empty:
                r_meta = df_meta[df_meta['nome_promotoria'].str.contains(u_sel[:10], na=False, case=False)]
            if not r_meta.empty:
                atrib = r_meta.iloc[0].get('Atribuição', 'Não informado')
                muni = r_meta.iloc[0].get('municipio_distrito', 'Não informado')
                npjs = str(r_meta.iloc[0].get('numero_promotorias_na_comarca', '1'))
                end = r_meta.iloc[0].get('Endereço', 'Não informado')
                cidade_pura = r_meta.iloc[0].get('municipio_distrito', '').split(',')[0].strip()

        pdf.linha_simetrica("1.9 Atribuições:", atrib)
        pdf.linha_simetrica("1.10 Municípios de atuação:", muni)
        pdf.linha_simetrica("1.11 Número de Promotorias:", npjs)
        pdf.linha_simetrica("1.12 Endereço:", end)

        # --- PÁGINA 2: DADOS DO PROMOTOR ---
        pdf.add_page(); pdf.secao("2 - EM RELAÇÃO AO PROMOTOR DE JUSTIÇA")
        pdf.linha_simetrica("2.1 Promotor(a) correicionado:", p_sel)

        hist_atena = "Sem registros."
        if df_atua is not None:
            import unicodedata
            def unaccent(s):
                if pd.isna(s): return ""
                return "".join(c for c in unicodedata.normalize('NFD', str(s)) if unicodedata.category(c) != 'Mn').upper()
            
            p_sel_no_accents = unaccent(p_sel)
            mask = df_atua[df_atua.columns[1]].apply(unaccent).str.contains(p_sel_no_accents, case=False, na=False)
            lts = df_atua[mask][df_atua.columns[0]].unique()
            if len(lts) > 0: hist_atena = "\n".join(lts)
        pdf.linha_simetrica("2.2 Lotações (Sistema Atena):", hist_atena)

        data_pj_col = next((c for c in df_form.columns if "04 - Data" in c), None)
        pdf.linha_simetrica("2.3 Data em que assumiu na PJ:", dados_f.get(data_pj_col, "N/I") if data_pj_col else "N/I")

        pdf.ln(2); pdf.set_font("Arial", "I", 11)
        pdf.multi_cell(0, 4, limpar_texto("Nota: O termo 'Lotações' foi utilizado para se referir ao histórico de lançamentos no Sistema Eletrônico Atena, em que o(a) Promotor(a) de Justiça possui algum registro."))

        # --- ITEM 3: ATENDIMENTOS REALIZADOS ---
        pdf.ln(6); pdf.secao("3 - ATENDIMENTOS REALIZADOS")
        w1, w2, w3 = 50, 90, 50
        h_header = 15 
        pdf.set_font("Arial", "B", 11); pdf.set_fill_color(210, 210, 210)
        x_s, y_s = pdf.get_x(), pdf.get_y()

        pdf.multi_cell(w1, h_header/2, limpar_texto("Total de Atendimentos\nno Periodo (TA)."), border=1, align="C", fill=True)
        pdf.set_xy(x_s + w1, y_s)
        pdf.multi_cell(w2, h_header/3, limpar_texto("Total de Atendimentos que\npermaneceram ou permanecem\naguardando providencias (A.FP)"), border=1, align="C", fill=True)
        pdf.set_xy(x_s + w1 + w2, y_s)
        pdf.multi_cell(w3, h_header/2, limpar_texto("Taxa de\nAcolhimento"), border=1, align="C", fill=True)

        val_ta, val_afp, val_tx = "0", "0", "0.00%"
        comarca_match = re.search(r'Comarca de\s+(.*)', u_sel, re.IGNORECASE)
        if df_55 is not None:
            num_pj = re.findall(r'\d+', u_sel)
            cidade = comarca_match.group(1).split()[0].upper() if comarca_match else ""

            def match_55(nm):
                nm = str(nm).upper()
                return (not num_pj or any(n in nm for n in num_pj)) and (cidade in nm)

            row_55 = df_55[df_55['nm_orgao_55'].apply(match_55)]
            if not row_55.empty:
                val_ta = str(row_55.iloc[0].get('Atendimentos_55', '0'))
                val_afp = str(row_55.iloc[0].get('Atendimentos_Fora_55', '0'))
                val_tx = str(row_55.iloc[0].get('TAXA_DE_ACOLHIMENTO_55', '0.00%'))

        pdf.set_font("Arial", "", 13); pdf.set_xy(x_s, y_s + h_header)
        pdf.cell(w1, 10, val_ta, border=1, align="C")
        pdf.cell(w2, 10, val_afp, border=1, align="C")
        pdf.cell(w3, 10, val_tx, border=1, align="C", ln=1)

        # --- MOTOR DE GRÁFICOS (REVISADO: 3 BARRAS VERTICAIS) ---
        def gerar_grafico_visual_especificado(col_t, filename, section_label):
            pdf.add_page()
            tipo_autos = "JUDICIAIS" if "Jud" in col_t else "EXTRAJUDICIAIS"
            pdf.secao(f"{section_label} - INDICADORES DE REGULARIDADE EM AUTOS {tipo_autos}")
            pdf.ln(5)

            if df_disp_fim is None:
                st.error(f"Erro: Base de dados não carregada.")
                return ""

            contexto = "Jud" if "Jud" in col_t else "Extr"
            c_taxa, c_posse, c_fora = col_t, f"Posse_{contexto}", f"Fora_{contexto}"

            def preparar_df(df):
                df_c = df.copy()
                for c in [c_taxa, c_posse, c_fora]:
                    if c in df_c.columns:
                        df_c[c] = df_c[c].apply(converter_valor)
                        if 'TR_' in c: df_c[c] = df_c[c].apply(lambda x: x*100 if x <= 1.5 else x)
                return df_c

            df_fim_c = preparar_df(df_disp_fim)
            num_pj_list = re.findall(r'\d+', u_sel)
            termos_cid = [t.upper() for t in re.findall(r'[A-Za-zÀ-ÿ]{4,}', u_sel) if t.upper() not in ['PROMOTORIA', 'JUSTIÇA', 'COMARCA']]

            def find_u(nm):
                nm = str(nm).upper()
                return all(t in nm for t in termos_cid) and (not num_pj_list or any(n in nm for n in num_pj_list))

            u_fim = df_fim_c[df_fim_c["nm_orgao"].apply(find_u)]

            if u_fim.empty:
                pdf.cell(0, 10, limpar_texto(f"Unidade {u_sel} não localizada."), ln=1)
                return

            # --- LEGENDA OTIMIZADA ---
            nome_org_bruto = str(u_fim.iloc[0]['nm_orgao']).upper()
            match_num = re.search(r'(\d+)', nome_org_bruto)
            num_str = f"{match_num.group(1)}ª " if match_num else ""
            cid_nome = (nome_org_bruto.split('-')[-1] if '-' in nome_org_bruto else nome_org_bruto.split(' DE ')[-1]).strip().title()
            
            # Tratativas de abreviação para nomes muito extensos
            cid_nome = cid_nome.replace("Santo Antonio", "Sto. Antônio").replace("Santo Antônio", "Sto. Antônio")
            if len(cid_nome) > 16 and " " in cid_nome:
                partes = cid_nome.split()
                meio = len(partes) // 2
                cid_nome = " ".join(partes[:meio]) + "\n" + " ".join(partes[meio:])  # type: ignore

            nome_legenda = f"{num_str}PJ\n{cid_nome}"
            cats = [nome_legenda, "Média Inicial", "Média Interm.", "Média Final", "Mdia MPGO"]

            plt.close('all')
            # Ajustamos a largura para 14 para aproximar os gráficos e diminuir o vazio
            fig, (ax1, ax2, ax3) = plt.subplots(1, 3, figsize=(14, 6))

            def plot_metric(ax, title, col, color_set):
                v_unid = u_fim[col].iloc[0]
                v_inicial = df_fim_c[df_fim_c['ENTRANCIA'].str.contains('INICIAL', na=False, case=False)][col].mean()
                v_inter = df_fim_c[df_fim_c['ENTRANCIA'].str.contains('INTERMEDI', na=False, case=False)][col].mean()
                v_final = df_fim_c[df_fim_c['ENTRANCIA'].str.contains('FINAL', na=False, case=False)][col].mean()
                v_mpgo = df_fim_c[col].mean()

                vals = [v_unid, v_inicial or 0, v_inter or 0, v_final or 0, v_mpgo or 0]

                # Aumentamos o 'width' para 0.85 para as barras ficarem "gordinhas"
                bars = ax.bar(cats, vals, color=color_set, zorder=3, width=0.85)
                ax.set_title(title, fontsize=13, fontweight='bold', pad=15)

                for i, v in enumerate(vals):
                    # Se a barra for grande o suficiente, colocamos o valor na metade dela com cor branca
                    if max(vals) > 0 and v >= max(vals) * 0.15:
                        y_pos = v / 2
                        cor_txt = 'white'
                        va_txt = 'center'
                    else:
                        y_pos = v + (max(vals) * 0.02) if max(vals) > 0 else 0.1
                        cor_txt = 'black'
                        va_txt = 'bottom'
                    
                    ax.text(i, y_pos, f"{v:.2f}", ha='center', va=va_txt, fontsize=16, fontweight='bold', color=cor_txt, rotation=90)

                ax.set_facecolor('white')
                for s in ['top', 'right', 'left']: ax.spines[s].set_visible(False)
                ax.yaxis.set_visible(False)
                ax.set_xticks(range(len(cats)))
                ax.set_xticklabels(cats, rotation=45, ha='right', fontsize=12, fontweight='bold')

            # Cores
            plot_metric(ax1, "Taxa de Regularidade(%)", c_taxa, ['#2E7D32', '#A5D6A7', '#A5D6A7', '#A5D6A7', '#BDBDBD'])
            plot_metric(ax2, "Autos em Posse", c_posse, ['#1976D2', '#90CAF9', '#90CAF9', '#90CAF9', '#BDBDBD'])
            plot_metric(ax3, "Autos Fora do Prazo", c_fora, ['#C62828', '#EF9A9A', '#EF9A9A', '#EF9A9A', '#BDBDBD'])

            plt.tight_layout(w_pad=2.0) # Espaçamento lateral reduzido entre os subplots
            fig.savefig(filename, dpi=150, bbox_inches='tight')
            pdf.image(filename, x=10, w=190)
            html_grafico = fig_to_html(fig) # GERA O HTML DO GRÁFICO
            os.remove(filename)
            plt.close(fig)
            return html_grafico # RETORNA PARA USAR NO EMAIL
        def find_unit_table(nm):
            nm = str(nm).upper()
            num_pj_list = re.findall(r'\d+', u_sel)
            comarca_match = re.search(r'Comarca de\s+(.*)', u_sel, re.IGNORECASE)
            cidade_match = comarca_match.group(1).split()[0].upper() if comarca_match else ""
            return (not num_pj_list or any(n in nm for n in num_pj_list)) and (cidade_match in nm)

        # --- PROCESSAMENTO JUDICIAL ---
        html_gj = gerar_grafico_visual_especificado("TR_Jud", "gj.png", "4.1")

        # --- DETERMINAÇÃO DE PENDÊNCIAS JUDICIAIS ---
        df_fj_u = df_fj[df_fj['Promotoria'].apply(find_unit_table)] if df_fj is not None else pd.DataFrame()

        pdf.set_x(10) 
        if df_fj_u.empty:
            pdf.ln(4)
            pdf.set_font("Arial", "", 12)
            txt_vazio_jud = "Não foram encontrados autos judiciais nessa condição"
            pdf.multi_cell(0, 5, limpar_texto(txt_vazio_jud), align="J")
        else:
            adicionar_tabela_pdf(pdf, df_fj_u, 'classe', "4.2 - LEVANTAMENTO DE AUTOS COM INCONSISTÊNCIAS (MAIS DE 40 DIAS)")
            pdf.ln(4); pdf.set_x(10)
            pdf.set_font("Arial", "", 12)
            txt_jud = f"""Os autos mencionados aguardavam manifestação do Ministério Público há mais de 40 (quarenta) dias.<br><br>Ante a constatação mencionada, destaca-se a necessidade de o Promotor de Justiça regularizar a atuação nos autos que permanecem aguardando parecer do Ministério Público."""
            pdf.multi_cell(0, 5, limpar_texto(txt_jud), align="J")

        # --- PROCESSAMENTO EXTRAJUDICIAL ---
        html_ge = gerar_grafico_visual_especificado("TR_Extr", "ge.png", "5.1")

        # --- DETERMINAÇÃO DE PENDÊNCIAS EXTRAJUDICIAIS ---
        df_fe_u = df_fe[df_fe['Promotoria'].apply(find_unit_table)] if df_fe is not None else pd.DataFrame()

        pdf.set_x(10) 
        if df_fe_u.empty:
            pdf.ln(4)
            pdf.set_font("Arial", "", 12)
            txt_vazio_ext = "De acordo com o item 5.2, referente aos autos extrajudiciais, verificou-se a ausência de pendências ou atrasos no período analisado."
            pdf.multi_cell(0, 5, limpar_texto(txt_vazio_ext), align="J")
        else:
            adicionar_tabela_pdf(pdf, df_fe_u, 'classe_completa', "5.2 - LEVANTAMENTO DE AUTOS COM INCONSISTÊNCIAS (PRAZO EXCEDIDO)")
            pdf.ln(4); pdf.set_x(10)
            pdf.set_font("Arial", "", 12)
            classes_presentes = df_fe_u['classe_completa'].unique()
            txt_ic = ""
            txt_nf = ""
            
            if any(c for c in classes_presentes if "INQUÉRITO CIVIL" in str(c).upper() or "PROCEDIMENTO ADMINISTRATIVO" in str(c).upper()):
                txt_ic = ("Os inquéritos civis, os procedimentos preparatórios e os procedimentos administrativos mencionados, encontravam-se paralisados, desprovidos da prorrogação do prazo para a conclusão, da conversão em inquérito civil (caso dos procedimentos preparatórios e administrativos), ou, se finalizados, da propositura da respectiva ação civil público ou do próprio arquivamento. <br><br> O procedimento de investigação criminal listado encontrava-se paralisado, desprovido da prorrogação do prazo para a conclusão, ou se finalizados, da promoção da respectiva ação penal ou do próprio arquivamento.")
                pdf.multi_cell(0, 5, limpar_texto(txt_ic), align="J")
                pdf.ln(2); pdf.set_x(10)

            if any(c for c in classes_presentes if "NOTÍCIA DE FATO" in str(c).upper()):
                txt_nf = ("As notícias de fato e notícias de fato criminais tramitavam na Promotoria de Justiça há mais de trinta dias estando ainda pendentes de análise e manifestação, seja para prorrogação de prazo para a conclusão, para simples arquivamento ou tomada de qualquer outra providência (instauração do procedimento cabível, por exemplo)")
                pdf.multi_cell(0, 5, limpar_texto(txt_nf), align="J")
                pdf.ln(2); pdf.set_x(10)

            txt_rec = ("Diante das constatações, destaca-se a necessidade de o Promotor de Justiça correcionado: <br><br> - Proceder ao exame do procedimento de investigação criminal relacionado, providenciando manifestação pela prorrogação do prazo para a conclusão ou, se já finalizado, pela promoção da respectiva ação penal ou pelo próprio arquivamento, nos termos da Resolução nº 07/2018, do Colégio de Procuradores de Justiça; <br><br> - Proceder à análise das notícias de fato listadas ante o tempo de permanência na Promotoria de Justiça, adotando a providência cabível, com a instauração de procedimento próprio, a prorrogação do prazo para a conclusão (quando ainda não ultrapassado o limite de 120 dias) ou, ainda, o próprio arquivamento; <br><br> - Proceder ao exame das notícias de fato criminais listadas, ante o tempo de permanência na Promotoria de Justiça, adotando a providência cabível, com a prorrogação do prazo para a conclusão (quando ainda não ultrapassado o limite de 120 dias), a instauração de procedimento investigatório criminal, o encaminhamento para o Juizado Especial Criminal, se a infração for de menor potencial ofensivo, a requisição de instauração de inquérito policial ou, ainda, se finalizado, a promoção da respectiva ação penal cabível ou, até mesmo, do próprio arquivamento, nos termos da Resolução nº 007/2018 do Colégio de Procuradores de Justiça. <br><br> ELEITORAL <br><br> As Notícias de Fato Eleitorais relacionadas encontravam-se pendentes de apreciação no prazo de 30 (trinta) dias, sem deliberação quanto à instauração de procedimento próprio, à proposição de medida cabível, à requisição de instauração de inquérito policial ou ao arquivamento, nos termos da Resolução CNMP nº 174/2017. <br><br> Os Procedimentos Preparatórios Eleitorais elencados encontravam-se com prazo de 60 (sessenta) dias expirado, desacompanhados de decisão fundamentada de prorrogação, de propositura da medida judicial cabível ou de promoção de arquivamento com remessa ao órgão revisional competente. <br><br> Os Procedimentos Investigatórios Criminais listados encontravam-se com prazo de 90 (noventa) dias superado, sem registro de prorrogação fundamentada ou de manifestação conclusiva quanto à propositura da ação penal, à celebração de Acordo de Não Persecução Penal (ANPP), à requisição de instauração de inquérito policial ou ao arquivamento com as comunicações devidas. <br><br> Os Procedimentos Administrativos mencionados encontravam-se com prazo de 6 (seis) meses vencido, desacompanhados de decisão fundamentada de prorrogação ou de promoção de arquivamento com a devida cientificação do noticiante e comunicação ao órgão superior, quando cabível. <br> Diante das constatações, destaca-se a necessidade de o Promotor Eleitoral: <br><br> Proceder à análise das Notícias de Fato relacionadas, deliberando, conforme o caso, pela instauração de Procedimento Preparatório Eleitoral ou Procedimento Investigatório Criminal, pela proposição da medida cabível, pela requisição de instauração de inquérito policial ou pelo arquivamento, observando-se os prazos regulamentares e a devida cientificação do noticiante, nos termos dos arts. 55 e 56 da Portaria PGR nº 1, de 9 de setembro de 2019; <br><br> Promover a regularização dos Procedimentos Preparatórios Eleitorais indicados, com decisão fundamentada acerca da prorrogação, da propositura das medidas judiciais cabíveis ou do arquivamento, com remessa ao órgão revisional competente, nos termos do art. 63 da Portaria PGR nº 1, de 9 de setembro de 2019; <br><br> Proceder ao exame dos Procedimentos Investigatórios Criminais listados, deliberando quanto à prorrogação do prazo, à propositura da ação penal, à eventual celebração de ANPP, à requisição de inquérito policial ou ao arquivamento, com observância das comunicações ao juízo competente e ao órgão revisional, nos termos do art. 72 da Portaria PGR nº 1, de 9 de setembro de 2019; <br><br> Regularizar a tramitação dos Procedimentos Administrativos eleitorais relacionados, promovendo a prorrogação fundamentada ou o arquivamento, com as comunicações cabíveis, nos termos do art. 81 da Portaria PGR nº 1, de 9 de setembro de 2019; ")

            pdf.multi_cell(0, 5, limpar_texto(txt_rec), align="J")

        # --- 6. DEMAIS OCORRÊNCIAS ---
        pdf.add_page()
        pdf.secao("6 - DEMAIS OCORRÊNCIAS")
        pdf.ln(2)

        def find_unit_robust_generic(nm_csv, u_sel_local):
            nm_csv = str(nm_csv).upper()
            u_sel_upper = str(u_sel_local).upper()
            nums_sel = re.findall(r'\d+', u_sel_upper)
            cidade_match = re.search(r'COMARCA DE\s+([A-ZÀ-Ÿ]+)', u_sel_upper)
            cidade_sel = cidade_match.group(1) if cidade_match else ""
            match_num = any(n in nm_csv for n in nums_sel) if nums_sel else True
            match_cid = (cidade_sel in nm_csv) if cidade_sel else True
            return match_num and match_cid

        # --- 6.1 ---
        df_613_u = df_613[df_613['nm_orgao_613'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_613 is not None else pd.DataFrame()
        if not df_613_u.empty:
            df_613_u = df_613_u[~df_613_u['nr_objeto_tramitacao_613'].astype(str).str.startswith('2026')]
        pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.cell(0, 8, limpar_texto("6.1 - Autos extrajudiciais há mais de 90 dias sem impulso"), ln=1, align="L")
        pdf.set_x(10)
        if not df_613_u.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(60, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(130, 7, "Classe", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_613_u.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(60, 6, limpar_texto(str(row['nr_objeto_tramitacao_613'])), border=1, align="C")
                pdf.cell(130, 6, limpar_texto(str(row['classe_613'])[:87]), border=1, ln=1)  # type: ignore
            pdf.ln(4); pdf.set_x(10)
            pdf.set_font("Arial", "", 12)
            txt_atraso_613 = ("Constatou-se, também, que os procedimentos relacionados no item 6, subitem 6.1, "
                             "deste relatório, aguardavam, à época da extração dos dados correcionais, "
                             "análise e manifestação do Ministério Público há mais de 90 (noventa) dias, "
                             "apesar de estarem providos com prorrogação do prazo para a conclusão. "
                             "Dessa forma, nos termos do artigo 28, parágrafo 2º, do Ato CGMP n. 113 de 2024, "
                             "sugere-se ao Promotor de Justiça correcionado que averigue se as diligências "
                             "já foram cumpridas, impulsionando os procedimentos para evitar que ocasionalmente "
                             "a tramitação dos autos extrapole o prazo para a conclusão, caso ainda não o tenha feito (Caráter orientativo).")
            pdf.multi_cell(0, 5, limpar_texto(txt_atraso_613), align="J")
        else:
            pdf.set_font("Arial", "", 12); pdf.multi_cell(0, 5, limpar_texto("Verificou-se que, no período analisado, não foram encontrados autos extrajudiciais sem impulso há mais de 90 dias."), align="J")

        # --- 6.2 ---
        df_614_u = df_614[df_614['nm_orgao_AG'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_614 is not None else pd.DataFrame()
        pdf.ln(5); pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.cell(0, 8, limpar_texto("6.2 - Atendimentos em andamento, desprovidos de autuação"), ln=1, align="L")
        pdf.set_x(10)
        if not df_614_u.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(95, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(95, 7, "Dias em Posse", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_614_u.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(95, 6, limpar_texto(str(row['nr_objeto_tramitacao_atend'])), border=1, align="C")
                pdf.cell(95, 6, limpar_texto(str(row['DIAS_EM_POSSE'])), border=1, ln=1, align="C")
            pdf.ln(4); pdf.set_x(10)
            pdf.set_font("Arial", "", 12)
            txt_atraso_614 = ("Os atendimentos listados no subitem 6.2 permaneciam, na época da extração dos dados, "
                             "aguardando análise e manifestação do Ministério Público acerca do respectivo "
                             "encerramento ou, na hipótese de haver providências a serem adotadas, da devida "
                             "autuação no sistema Atena. "
                             "Ante as constatações mencionadas, não obstante o caráter preliminar deste relatório, "
                             "destaca-se a necessidade de o Promotor de Justiça proceder à autuação do atendimento "
                             "listado no subitem 6.2, caso ainda estejam sendo tomadas medidas voltadas à resolução "
                             "do caso, ou ao encerramento eletrônico, sem prejuízo de, doravante, proceder de igual "
                             "modo, uma vez que o recomendável é que  os atendimentos sejam analisados tão logo "
                             "realizados na Unidade.")
            pdf.multi_cell(0, 5, limpar_texto(txt_atraso_614), align="J")
        else:
            pdf.set_font("Arial", "", 12); pdf.multi_cell(0, 5, limpar_texto("Verificou-se que, no período analisado, não foram encontrados atendimentos em andamento desprovidos de atuação."), align="J")

        # --- 6.3 ---
        df_615_u = df_615[df_615['nm_orgao_615'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_615 is not None else pd.DataFrame()
        pdf.ln(5)
        if pdf.get_y() > 240: pdf.add_page()
        pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto("6.3 - INQUÉRITOS CIVIS PÚBLICOS, PROCEDIMENTOS PREPARATÓRIOS E PROCEDIMENTOS ADMINISTRATIVOS DE ACOMPANHAMENTOS DE TAC, ARQUIVADOS ELETRONICAMENTE E NÃO REMETIDOS AO CSMP."), align="L")
        pdf.set_x(10)
        if not df_615_u.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(40, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(100, 7, "Classe", border=1, fill=True, align="C")
            pdf.cell(50, 7, "Data de Arquivamento", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_615_u.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(40, 6, limpar_texto(str(row['nr_objeto_tramitacao_615'])), border=1, align="C")
                pdf.cell(100, 6, limpar_texto(str(row['classe_615'])[:62]), border=1)  # type: ignore
                pdf.cell(50, 6, limpar_texto(str(row['dth_arquivamento'])), border=1, ln=1, align="C")
            pdf.ln(4); pdf.set_x(10)
            pdf.set_font("Arial", "", 12)
            txt_orienta_615 = (" Não foram identificados autos nessa condição. <br><br> Não foi localizado o registro de encaminhamento dos autos relacionados ao Conselho Superior do Ministério Público, para a devida homologação da promoção de arquivamento. <br><br> Assim, destaca-se a necessidade de o Promotor de Justiça proceder à análise dos autos extrajudiciais listados, promovendo a remessa dos feitos ao Conselho Superior do Ministério Público para homologação do respectivo arquivamento, nos termos da Resolução nº 09/2018 do Colégio de Procuradores de Justiça. <br><br> Caso seja verificado não haver necessidade de encaminhar os autos ao referido Órgão, o membro correcionado deverá apresentar a justificativa a esta Corregedoria Geral. ")
            pdf.multi_cell(0, 5, limpar_texto(txt_orienta_615), align="J")
        else:
            pdf.set_font("Arial", "", 12); pdf.multi_cell(0, 5, limpar_texto("Verificou-se que, no período analisado, não foram encontrados procedimentos arquivados e não remetidos ao CSMP."), align="J")

        # --- 6.4 ---
        pdf.ln(5)
        if pdf.get_y() > 250: pdf.add_page()
        pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.cell(0, 8, limpar_texto("6.4 - EM RELAÇÃO À TAXONOMIA"), ln=1, align="L")

        # 6.4.1
        df_621_u = df_621[df_621['nm_orgao_621'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_621 is not None else pd.DataFrame()
        pdf.ln(2); pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(f"6.4.1 - Inquéritos Civis Públicos, Procedimentos Administrativos, Procedimentos Investigatórios Criminais, sem o movimento Portaria (Total: {len(df_621_u)})"), align="L")
        pdf.set_x(10)
        if not df_621_u.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(60, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(130, 7, "Classe", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_621_u.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(60, 6, limpar_texto(str(row['nr_objeto_tramitacao_621'])), border=1, align="C")
                pdf.cell(130, 6, limpar_texto(str(row['classe_621'])[:87]), border=1, ln=1)  # type: ignore
        else:
            pass 

        # 6.4.2
        df_622_u = df_622[df_622['nm_orgao_622'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_622 is not None else pd.DataFrame()
        pdf.ln(2); pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(f"6.4.2 - Notícias de Fato com movimento \"Portaria\" (Total: {len(df_622_u)})"), align="L")
        pdf.set_x(10)
        if not df_622_u.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(60, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(130, 7, "Classe", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_622_u.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(60, 6, limpar_texto(str(row['nr_objeto_tramitacao_622'])), border=1, align="C")
                pdf.cell(130, 6, limpar_texto(str(row['classe_622'])[:87]), border=1, ln=1)  # type: ignore
        else:
            pass 

        # 6.4.3
        df_623_u = df_623[df_623['nm_orgao_623'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_623 is not None else pd.DataFrame()
        pdf.ln(2); pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(f"6.4.3 - Procedimentos Prorrogados sem o movimento \"Prorrogação de Prazo de Investigação\" (Total: {len(df_623_u)})"), align="L")
        pdf.set_x(10)
        if not df_623_u.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(60, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(130, 7, "Classe", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_623_u.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(60, 6, limpar_texto(str(row['nr_objeto_tramitacao_623'])), border=1, align="C")
                pdf.cell(130, 6, limpar_texto(str(row['classe_623'])[:87]), border=1, ln=1)  # type: ignore
        else:
            pass 

        if not df_621_u.empty or not df_622_u.empty or not df_623_u.empty:
            pdf.ln(4); pdf.set_x(10)
            pdf.set_font("Arial", "", 12)
            txt_taxonomia_final = ("No que diz respeito à alimentação do sistema Atena, bem como ao atendimento das "
                                  "definições taxonômicas contidas nas Tabelas Unificadas do Ministério Público, criadas "
                                  "pela Resolução CNMP nº 63/2010, de 1º de dezembro de 2010, verificou-se que os autos "
                                  "relacionados nos subitens 6.4.1, 6.4.2 e 6.4.3, deste relatório, contavam com "
                                  "inconsistências no lançamento de movimentos no sistema Atena.\n\n"
                                  "Diante disso, orienta-se que os servidores da Promotoria de Justiça sejam devidamente "
                                  "instruídos a observar a correta alimentação do sistema Atena, especialmente no tocante "
                                  "à definições taxonômicas previstas para o Ministério Público, uma vez que a exatidão "
                                  "dessas informações impacta diretamente o levantamento estatístico da unidade ministerial "
                                  "e os indicadores de produtividade do membro da Instituição (Caráter orientativo).")
            pdf.multi_cell(0, 5, limpar_texto(txt_taxonomia_final), align="J")

        # --- 6.5 ---
        df_65_u = df_65[df_65['nm_orgao_Posse'].apply(lambda x: find_unit_robust_generic(x, u_sel))] if df_65 is not None else pd.DataFrame()
        if not df_65_u.empty:
            df_65_u = df_65_u.drop_duplicates(subset=['nr_objeto_tramitacao'])

        pdf.ln(5)
        if pdf.get_y() > 240: pdf.add_page()
        pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.cell(0, 8, limpar_texto("6.5 - PROCEDIMENTOS INVESTIGATÓRIOS COM MAIS DE TRÊS ANOS DE TRAMITAÇÃO"), ln=1, align="L")

        pdf.ln(2); pdf.set_font("Arial", "", 12); pdf.set_x(10)
        txt_intro_65 = ("Com o propósito de aferir o cumprimento das Recomendações nº 001 e nº 002, ambas datadas de 6 de junho de 2025 "
                        "e oriundas desta Corregedoria-Geral (Recomendações Genéricas nº 2025005860909 e nº 2025005862512), "
                        "foram arrolados os Inquéritos Civis (IC) e os Procedimentos Investigatórios Criminais (PIC-MP) com tramitação "
                        "superior a 3 (três) anos na respectiva Promotoria de Justiça (item 6, subitem 6.5, deste relatório).")
        pdf.multi_cell(0, 5, limpar_texto(txt_intro_65), align="J")

        df_ic_3 = df_65_u[
            (df_65_u['classe_hist_completa'].str.contains("Inquérito Civil", na=False, case=False)) &
            (df_65_u['status_instauracao'].str.contains("Mais de 3 anos", na=False, case=False))
        ]
        pdf.ln(2); pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(f"6.5.1 - Inquéritos Civis (Total: {len(df_ic_3)})"), align="L")
        pdf.set_x(10)
        if not df_ic_3.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(60, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(130, 7, "Classe", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_ic_3.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(60, 6, limpar_texto(str(row['nr_objeto_tramitacao'])), border=1, align="C")
                pdf.cell(130, 6, limpar_texto(str(row['classe_hist_completa'])[:87]), border=1, ln=1)  # type: ignore

            pdf.ln(4); pdf.set_font("Arial", "", 12); pdf.set_x(10)
            txt_ic_3 = (f"Na data da extração dos dados, qual seja, {d14.strftime('%d/%m/%Y')}, identificou-se um total de {len(df_ic_3)} "
                        f"Inquéritos Civis Públicos em tramitação há mais de 3 (três) anos, todos devidamente relacionados no subitem 6.5.1 do presente relatório.\n\n"
                        f"Ante as constatações mencionadas, não obstante o caráter preliminar deste relatório, destaca-se a necessidade de o Promotor de Justiça "
                        f"envidar esforços para o encerramento da investigação instaurada no inquérito civil mencionado no item 6, subitem 6.5.1, deste relatório. "
                        f"Na hipótese de ser necessária a manutenção da investigação, deverá ser apresentada fundamentação expressa, devidamente justificada nos autos "
                        f"dos respectivos procedimentos, demonstrando a imprescindibilidade de sua continuidade e a utilidade dos resultados esperados das diligências em curso, "
                        f"em conformidade com as Recomendações nº 2025005860909 e nº 2025005862512, ambas expedidas pela Corregedoria-Geral.")
            pdf.multi_cell(0, 5, limpar_texto(txt_ic_3), align="J")
        else:
            pdf.set_font("Arial", "", 12); pdf.set_x(10)
            pdf.multi_cell(0, 5, limpar_texto("Verificou-se a ausência de Inquéritos Civis (IC) com tramitação superior a 3 anos."), align="J")

        df_pic_3 = df_65_u[
            (df_65_u['classe_hist_completa'].str.contains("Procedimento Investigatório Criminal", na=False, case=False)) &
            (df_65_u['status_instauracao'].str.contains("Mais de 3 anos", na=False, case=False))
        ]
        pdf.ln(4); pdf.set_font("Arial", "B", 13); pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(f"6.5.2 - Procedimento Investigatório Criminal - PIC (Total: {len(df_pic_3)})"), align="L")
        pdf.set_x(10)
        if not df_pic_3.empty:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(60, 7, "Número", border=1, fill=True, align="C")
            pdf.cell(130, 7, "Classe", border=1, fill=True, ln=1, align="C")
            pdf.set_font("Arial", "", 9)
            for _, row in df_pic_3.iterrows():
                if pdf.get_y() > 270: pdf.add_page()
                pdf.cell(60, 6, limpar_texto(str(row['nr_objeto_tramitacao'])), border=1, align="C")
                pdf.cell(130, 6, limpar_texto(str(row['classe_hist_completa'])[:87]), border=1, ln=1)  # type: ignore

            pdf.ln(4); pdf.set_font("Arial", "", 12); pdf.set_x(10)
            txt_pic_3 = (f"Na data da extração dos dados, qual seja, {d14.strftime('%d/%m/%Y')}, identificou-se um total de {len(df_pic_3)} "
                        f"Procedimentos Investigatórios Criminais (PIC) em tramitação há mais de 3 (três) anos, todos devidamente relacionados no subitem 6.5.2 do presente relatório.\n\n"
                        f"Ante as constatações mencionadas, não obstante o caráter preliminar deste relatório, destaca-se a necessidade de o Promotor de Justiça "
                        f"envidar esforços para o encerramento da investigação instaurada no procedimento investigatório criminal mencionado no item 6, subitem 6.5.2, deste relatório. "
                        f"Na hipótese de ser necessária a manutenção da investigação, deverá ser apresentada fundamentação expressa, devidamente justificada nos autos "
                        f"dos respectivos procedimentos, demonstrando a imprescindibilidade de sua continuidade e a utilidade dos resultados esperados das diligências em curso, "
                        f"em conformidade com as Recomendações nº 2025005860909 e nº 2025005862512, ambas expedidas pela Corregedoria-Geral.")
            pdf.multi_cell(0, 5, limpar_texto(txt_pic_3), align="J")
        else:
            pdf.set_font("Arial", "", 12); pdf.set_x(10)
            pdf.multi_cell(0, 5, limpar_texto("Verificou-se a ausência de Procedimentos Investigatórios Criminais (PIC) com tramitação superior a 3 anos."), align="J")

        # --- 7. RELAÇÃO DE UNIDADES A SEREM INSPECIONADAS ---
        pdf.add_page()
        pdf.secao("7 - RELAÇÃO DE UNIDADES A SEREM INSPECIONADAS E A SITUAÇÃO DAS VISITAS")
        pdf.ln(4)

        def normalizar(texto):
            return re.sub(r'\s+', ' ', str(texto).strip().upper())

        u_sel_norm = normalizar(u_sel)
        df_visitas_u = df_visitas[df_visitas['Promotoria'].apply(lambda x: normalizar(x) == u_sel_norm)] if df_visitas is not None else pd.DataFrame()

        tem_atribuicao = True
        if not df_visitas_u.empty:
            primeira_unidade = str(df_visitas_u.iloc[0]['Unidade']).lower()
            if "não detém atribuição" in primeira_unidade:
                tem_atribuicao = False

        if not df_visitas_u.empty and tem_atribuicao:
            pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
            pdf.cell(75, 7, "Unidade", border=1, fill=True, align="C")
            pdf.cell(55, 7, "Natureza", border=1, fill=True, align="C")
            pdf.cell(30, 7, "Pendências", border=1, fill=True, align="C")
            pdf.cell(30, 7, "Data da verificação", border=1, fill=True, ln=1, align="C")

            pdf.set_font("Arial", "", 9)
            unidades_com_pendencia = []

            for _, row in df_visitas_u.iterrows():
                data_f, ano_v = "", ""
                val_data = str(row['DT_CERTIDAO']).strip()
                if val_data and val_data != 'nan':
                    try:
                        data_raw = val_data.split(' ')[0]
                        data_obj = datetime.strptime(data_raw, '%Y-%m-%d')
                        data_f = data_obj.strftime('%d/%m/%Y')
                    except:
                        data_f = val_data

                raw_ano = row.get('ANO_VISITA')
                if pd.isna(raw_ano) or str(raw_ano).strip() == '':
                    ano_v = val_data[:4] if val_data != 'nan' else ""  # type: ignore
                else:
                    try: ano_v = str(int(float(raw_ano)))
                    except: ano_v = str(raw_ano).strip()

                unidade, natureza = str(row['Unidade']), str(row['Natureza'])
                pendencia = str(row['Pendências']).strip().lower()

                if pendencia != "não":
                    unidades_com_pendencia.append({"nome": unidade, "ano": ano_v})

                lines_unid = pdf.multi_cell(75, 4, limpar_texto(unidade), split_only=True)
                lines_nat = pdf.multi_cell(55, 4, limpar_texto(natureza), split_only=True)
                h_linha = max(len(lines_unid), len(lines_nat)) * 4.5
                if h_linha < 6: h_linha = 6

                if pdf.get_y() + h_linha > 275:
                    pdf.add_page()
                    pdf.set_fill_color(200, 200, 200); pdf.set_font("Arial", "B", 11)
                    pdf.cell(75, 7, "Unidade", border=1, fill=True, align="C")
                    pdf.cell(55, 7, "Natureza", border=1, fill=True, align="C")
                    pdf.cell(30, 7, "Pendências", border=1, fill=True, align="C")
                    pdf.cell(30, 7, "Data da verificação", border=1, fill=True, ln=1, align="C")
                    pdf.set_font("Arial", "", 9)

                curr_x, curr_y = pdf.get_x(), pdf.get_y()
                pdf.multi_cell(75, h_linha/len(lines_unid), limpar_texto(unidade), border=1, align="L")
                pdf.set_xy(curr_x + 75, curr_y)
                pdf.multi_cell(55, h_linha/len(lines_nat), limpar_texto(natureza), border=1, align="L")
                pdf.set_xy(curr_x + 130, curr_y)
                pdf.cell(30, h_linha, limpar_texto(str(row['Pendências'])), border=1, align="C")
                pdf.cell(30, h_linha, limpar_texto(data_f), border=1, ln=1, align="C")

            pdf.ln(4); pdf.set_font("Arial", "", 12)
            if unidades_com_pendencia:
                for item in unidades_com_pendencia:
                    txt_pend = (f"Ressalta-se, por fim, quanto às visitas e inspeções, que não foi localizado o registro de "
                                f"encaminhamento do Relatório da Visita e Inspeção à {item['nome']} referente a {item['ano']}.\n\n"
                                f"Ante as constatações mencionadas, destaca-se a necessidade de o Promotor de Justiça providenciar a "
                                f"remessa dos Formulários de Visita e Inspeção à {item['nome']} referente a {item['ano']}.")
                    pdf.multi_cell(0, 5, limpar_texto(txt_pend), align="J")
                    pdf.ln(2)
            else:
                pdf.multi_cell(0, 5, limpar_texto("Verificou-se que, no período analisado, não foram encontradas pendências relativas ao encaminhamento de relatórios de visitas e inspeções."), align="J")
        else:
            pdf.set_font("Arial", "", 13)
            txt_sem_atrib = (f"Verificou-se que a {u_sel} não detém atribuição para a realização das visitas e "
                             "inspeções obrigatórias regulamentadas pelo Conselho Nacional do Ministério Público.")
            pdf.multi_cell(0, 6, limpar_texto(txt_sem_atrib), align="J")
        pdf.secao("8 - EM RELAÇÃO À RESIDÊNCIA FORA DA COMARCA ")
        pdf.ln(15)
        # --- AVALIAÇÃO GERAL ---
        pdf.add_page()
        pdf.secao("AVALIAÇÃO GERAL")
        pdf.ln(5)
        pdf.set_font("Arial", "", 13)
        pdf.set_x(10) # Garante início na margem esquerda

        cargo_raw = str(dados_f.get('02 - Status', '')).lower()
        cargo_f = "titular" if "titular" in cargo_raw else "substituto(a)"

        # Formatação do mês em Português
        meses_pt = {1: "janeiro", 2: "fevereiro", 3: "março", 4: "abril", 5: "maio", 6: "junho", 
                    7: "julho", 8: "agosto", 9: "setembro", 10: "outubro", 11: "novembro", 12: "dezembro"}
        data_extensa_edital = f"{edital_data.day} de {meses_pt[edital_data.month]} de {edital_data.year}"

        txt_av_1 = (f"Em conformidade com o Edital de Correição Ordinária nº {edital_num}, de {data_extensa_edital}, "
                    f"realizar-se-á correição ordinária na  {u_sel}, na modalidade híbrida, com abertura presencial, sendo que a sessão pública ocorrerá no dia "
                    f"{d13.strftime('%d/%m/%Y')} às {h13}. oportunidade em que será entregue o presente Relatório Preliminar de Correição, consignando-se, ainda, que o(a) Promotor(a) de Justiça da Promotoria de Justiça correcionada será cientificado(a) formalmente por meio do sistema eletrônico Atena. ")

        txt_av_2 = ("Considerando as constatações registradas e com o propósito de manter o alinhamento institucional com as diretrizes da Corregedoria Nacional do Conselho Nacional do Ministério Público, registra-se que o prazo de 5 (cinco) dias para ciência e eventual manifestação terá início a partir da efetiva cientificação no sistema eletrônico Atena." )

        pdf.multi_cell(0, 6, limpar_texto(txt_av_1), align="J")
        pdf.ln(4)
        pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(txt_av_2), align="J")

        # --- 2. PROVIDÊNCIA A SER ADOTADA ---
        pdf.ln(4)
        pdf.set_font("Arial", "B", 13)
        pdf.set_x(10)
        pdf.cell(0, 8, limpar_texto("2. Providência a Ser Adotada"), ln=1, align="L")
        pdf.set_font("Arial", "", 13)
        pdf.set_x(10)

        txt_prov = (f"Considerando as constatações mencionadas e com o objetivo de alinhar e harmonizar a atuação desta "
                    f"Corregedoria-Geral com a da Corregedoria Nacional do Conselho Nacional do Ministério Público, sugere-se o "
                    f"envio do presente Relatório Preliminar de Correição Ordinária ao(à) Promotor(a) de Justiça {p_sel}, "
                    f"{cargo_f} da Promotoria de Justiça correcionada, para ciência e eventual manifestação, no prazo de 5 (cinco) dias.")

        pdf.multi_cell(0, 6, limpar_texto(txt_prov), align="J")

        # --- FECHO E ASSINATURA ---
        promotores_aux_map = {
            "Carlos Alexandre Marques": "1º Promotor de Justiça Corregedor - Chefe da Secretaria",
            "Jonisy Ferreira Figueiredo": "2ª Promotora de Justiça Corregedora",
            "Fausto Campos Faquineli": "3º Promotor de Justiça Corregedor",
            "Sérgio de Sousa Costa": "4º Promotor de Justiça Corregedor",
            "Rômulo Corrêa de Paula": "5º Promotor de Justiça Corregedor"
        }

        pdf.ln(20)
        pdf.set_font("Arial", "B", 13)
        pdf.set_x(10) 
        pdf.write(6, limpar_texto("CORREGEDORIA-GERAL DO MINISTÉRIO PÚBLICO, "))
        pdf.set_font("Arial", "", 13)
        pdf.write(6, limpar_texto("em Goiânia, datado e assinado eletronicamente."))

        pdf.ln(10)
        pdf.set_font("Arial", "B", 13)
        pdf.set_x(10)
        pdf.multi_cell(0, 6, limpar_texto(p_aux), align="C")

        pdf.set_font("Arial", "", 13)
        pdf.set_x(10)
        cargo_auxiliar = promotores_aux_map.get(p_aux, "")
        pdf.multi_cell(0, 6, limpar_texto(cargo_auxiliar), align="C")

        # --- FINALIZAÇÃO E DOWNLOAD ---
    # --- FINALIZAÇÃO E GERAÇÃO DE CONTEÚDO (PDF + HTML) ---
     # --- FINALIZAÇÃO E GERAÇÃO DE CONTEÚDO (PDF + HTML) ---
        try:
            # --- INICIALIZAÇÃO DE SEGURANÇA ---

            # 1. FINALIZAÇÃO DO PDF
            pdf_output = pdf.output(dest='S')
            if isinstance(pdf_output, str):
                pdf_bytes = pdf_output.encode('latin-1', 'replace')
            else:
                pdf_bytes = bytes(pdf_output)
            filename_pdf = f"Relatorio_{u_sel.replace(' ', '_')}.pdf"

            # 2. CONFIGURAÇÃO DOS ESTILOS DO HTML
            style_titulo = "background-color: #B3B3B3; color: black; padding: 5px; font-weight: bold; font-size: 14pt; text-align: center; border: 1px solid #000; margin-top: 15px;"
            style_sub = "font-weight: bold; font-size: 13pt; color: #44546A; margin-top: 10px; margin-bottom: 5px;"
            style_texto = "font-size: 13pt; text-align: justify; line-height: 1.5; margin-bottom: 10px;"

            def formatar_tabela_html_v3(df, col_classe, titulo_tabela, mostrar_prazo=False, mostrar_referencia=False):
              if df is None or df.empty: 
                  return f"<div style='{style_titulo}'>{titulo_tabela}</div>"

# Cabeçalhos dinâmicos
              col_ref_th = "<td style='border:1px solid #000;text-align:center;font-weight:bold;'>Data Ref.</td>" if mostrar_referencia else ""
              col_prazo_th = "<td style='border:1px solid #000;text-align:center;font-weight:bold;'>Tempo (Dias)</td>" if mostrar_prazo else ""

              rows_html = "" # Variável renomeada para evitar conflito
              for _, r in df.iterrows():  # type: ignore
                 col_num = [c for c in df.columns if 'nr_objeto' in str(c).lower() or 'numero' in str(c).lower()]  # type: ignore
                 num = r.get(col_num[0], 'N/I') if col_num else 'N/I'
                 classe = str(r.get(col_classe, 'N/I'))[:80]  # type: ignore

    # Coluna Data Referência
                 col_ref_td = ""
                 if mostrar_referencia:
                   val_ref = r.get('dth_referencia', r.get('dth_arquivamento', '-'))
                   try: 
                     if pd.notna(val_ref): val_ref = pd.to_datetime(val_ref).strftime('%d/%m/%Y')
                   except: pass
                   col_ref_td = f"<td style='border:1px solid #000;padding:4px;text-align:center;'>{val_ref}</td>"
# Busca a coluna de número (nr_objeto ou numero)
                   col_num_list = [c for c in df.columns if 'nr_objeto' in str(c).lower() or 'numero' in str(c).lower()]
                   num_raw = r.get(col_num_list[0]) if col_num_list else None

# LÓGICA DA TABELA 7: Se for nulo/NaN, vira "0"
                   if pd.isna(num_raw) or str(num_raw).strip().lower() == 'nan':
                      num = "0"
                   else:
                     num = str(num_raw)
    # Coluna Tempo
                 col_prazo_td = ""
                 if mostrar_prazo:
                   val_tempo = r.get('Tempo', r.get('DIAS_EM_POSSE', '-'))
                   col_prazo_td = f"<td style='border:1px solid #000;padding:4px;text-align:center;'>{val_tempo}</td>"

                 rows_html += f"""
                 <tr>
                     <td style='border:1px solid #000;padding:4px;'>{num}</td>
                     <td style='border:1px solid #000;padding:4px;'>{classe}</td>
                     {col_ref_td}
                     {col_prazo_td}
                 </tr>"""

# O RETURN deve estar fora do loop 'for' e sem chaves soltas
              return f"""
               <div style='{style_titulo}'>{titulo_tabela}</div>
               <table style='width:100%; border-collapse:collapse; font-size:12pt; font-family:Arial; margin-bottom:10px;'>
                   <tr style='background:#E6E6E6; font-weight:bold;'>
                      <td style='border:1px solid #000; width:20%; text-align:center;'>Número</td>
                      <td style='border:1px solid #000; width:50%;'>Classe / Descrição</td>
                      {col_ref_th}
                      {col_prazo_th}
                   </tr>
                   {rows_html}
             </table>"""
            # 3. PREPARAÇÃO DOS TEXTOS (IDÊNTICOS AO PDF)
            txt_pendencia_jud = txt_jud if not df_fj_u.empty else "Não foram encontrados autos judiciais nessa condição"
            txt_pendencia_ext = ""
            if df_fe_u.empty:
                txt_pendencia_ext = "Não foram encontrados autos extrajudiciais nessa condição"
            else:
                if any(c for c in df_fe_u['classe_completa'].unique() if "PROCEDIMENTOS DO MP" in str(c).upper()):
                    txt_pendencia_ext += f"<p>{txt_ic}</p>"
                if any(c for c in df_fe_u['classe_completa'].unique() if "NOTCI DE FAO" in str(c).upper()):
                    txt_pendencia_ext += f"<p>{txt_nf}</p>"
                txt_pendencia_ext += f"<p>{txt_rec}</p>"
            # 4. MONTAGEM DA STRING FINAL DO HTML
          # --- CÁLCULO DE TOTAIS PARA O TEXTO DA SEÇÃO 4.1 ---
            total_jud = 0
            atraso_jud = 0
            taxa_reg_jud = 0.0

          # --- CÁLCULO DE TOTAIS PARA O TEXTO DA SEÇÃO 5.1 (Extrajudicial) ---
            total_extr = 0
            atraso_extr = 0
            taxa_reg_extr = 0.0

            if df_disp_fim is not None:
                # Reutiliza a lógica de busca de unidade que você já usa nos gráficos
                num_pj_list = re.findall(r'\d+', u_sel)
                termos_cid = [t.upper() for t in re.findall(r'[A-Za-zÀ-ÿ]{4,}', u_sel) if t.upper() not in ['PROMOTORIA', 'JUSTIÇA', 'COMARCA']]

                def encontrar_u(nm):
                    nm = str(nm).upper()
                    return all(t in nm for t in termos_cid) and (not num_pj_list or any(n in nm for n in num_pj_list))

                u_dados = df_disp_fim[df_disp_fim["nm_orgao"].apply(encontrar_u)]

                if not u_dados.empty:
                    # Pega os valores das colunas que você usa no gráfico
                    total_jud = int(converter_valor(u_dados.iloc[0].get('Posse_Jud', 0)))
                    atraso_jud = int(converter_valor(u_dados.iloc[0].get('Fora_Jud', 0)))
                    taxa_reg_jud = converter_valor(u_dados.iloc[0].get('TR_Jud', 0))

                    # Garante que se o valor veio como decimal (ex: 0.94), converte para percentual (94.0)
                    if taxa_reg_jud <= 1.0 and taxa_reg_jud > 0:
                        taxa_reg_jud = round(float(taxa_reg_jud) * 100, 2)  # type: ignore
                    else:
                        taxa_reg_jud = round(float(taxa_reg_jud), 2)  # type: ignore

                u_dados_ext = df_disp_fim[df_disp_fim["nm_orgao"].apply(encontrar_u)]

                if not u_dados_ext.empty:
                    # Pega os valores das colunas extrajudiciais conforme a planilha base
                    total_extr = int(converter_valor(u_dados_ext.iloc[0].get('Posse_Extr', 0)))
                    atraso_extr = int(converter_valor(u_dados_ext.iloc[0].get('Fora_Extr', 0)))
                    taxa_reg_extr = converter_valor(u_dados_ext.iloc[0].get('TR_Extr', 0))

                    # Ajuste de escala (decimal para percentual)
                    if taxa_reg_extr <= 1.5 and taxa_reg_extr > 0:
                        taxa_reg_extr = round(float(taxa_reg_extr) * 100, 2)  # type: ignore
                    else:
                        taxa_reg_extr = round(float(taxa_reg_extr), 2)  # type: ignore
            # --- PREPARAÇÃO MANUAL DA TABELA 7 (INSPEÇÕES) ---
            # --- PREPARAÇÃO MANUAL DA TABELA 7 (INSPEÇÕES) ---
                # --- PREPARAÇÃO MANUAL DA TABELA 7 (INSPEÇÕES) ---
            txt_inspecao = "Verificou-se que, no período analisado, não foram encontradas pendências relativas ao encaminhamento de relatórios de visitas e inspeções."
            rows_visitas = ""
            if df_visitas_u is not None and not df_visitas_u.empty:
                for _, row in df_visitas_u.iterrows():
                    val_data = str(row.get('DT_CERTIDAO', '')).strip()
                    data_f = "-"
                    if val_data and val_data.lower() != 'nan':
                        try:
                            data_f = pd.to_datetime(val_data.split(' ')[0]).strftime('%d/%m/%Y')
                        except:
                            data_f = val_data
                    # ESTA LINHA ABAIXO PRECISA DE 2 TABS (ESTAR DENTRO DO FOR)
                    rows_visitas += f"""
                    <tr>
                        <td style='border:1px solid #000; padding:4px;'>{row.get('Unidade', 'N/I')}</td>
                        <td style='border:1px solid #000; padding:4px;'>{row.get('Natureza', 'N/I')}</td>
                        <td style='border:1px solid #000; padding:4px; text-align:center;'>{row.get('Pendências', 'N/I')}</td>
                        <td style='border:1px solid #000; padding:4px; text-align:center;'>{data_f}</td>
                    </tr>"""

                # Estrutura da tabela
                html_tabela_7 = f"""
                <div style='{style_titulo}'>7.1 - Situação das Visitas e Inspeções</div>
                <table style='width:100%; border-collapse:collapse; font-size:12pt; font-family:Arial; margin-bottom:10px;'>
                    <tr style='background:#E6E6E6; font-weight:bold; text-align:center;'>
                        <td style='border:1px solid #000; width:40%;'>Unidade</td>
                        <td style='border:1px solid #000; width:30%;'>Natureza</td>
                        <td style='border:1px solid #000; width:15%;'>Pendências</td>
                        <td style='border:1px solid #000; width:15%;'>Data da verificação</td>
                    </tr>
                    {rows_visitas if rows_visitas != "" else "<tr><td colspan='4' style='text-align:center; padding:5px;'>Sem registros encontrados.</td></tr>"}
                </table>
                """
            html_final = f"""
            <div style="font-family: Arial; max-width: 800px; margin: auto; border: 1px solid #ccc; padding: 40px; background: white; color: black;">
                <div style="text-align: center; margin-bottom: 30px;">
                    <h2 style="margin:0;">RELATÓRIO PRELIMINAR DA CORREIÇÃO ORDINÁRIA</h2>
                    <h3 style="margin:5px 0;">{u_sel.upper()}</h3>
                </div>
                <div style="{style_titulo}">1 - DADOS GERAIS DA CORREIÇÃO</div>
                  <div style="margin-top:5px; font-size:13pt;">
                   <strong>1.1 Promotoria de Justiça - período correicional:</strong> {d1_i.strftime('%d/%m/%Y')} - {d1_f.strftime('%d/%m/%Y')} ({calcular_meses(d1_i, d1_f)})<br>
                   <strong>1.2 Promotor(a) de Justiça - período de exercício em Promotorias de Justiça no período analisado:</strong> {d2_i.strftime('%d/%m/%Y')} - {d2_f.strftime('%d/%m/%Y')} ({calcular_meses(d2_i, d2_f)})<br>
                   <strong>1.3 Data da abertura da correição:</strong> {d13.strftime('%d/%m/%Y')} às {h13}<br>
                   <strong>1.4 Data da extração dos dados:</strong> {d14.strftime('%d/%m/%Y')}<br>
                   <strong>1.5 Corregedor-Geral:</strong> {cor_sel}<br>
                   <strong>1.6 Promotor(a) Corregedor(a):</strong> {p_aux}<br>
                   <strong>1.7 Servidores integrantes da equipe correcional:</strong> {", ".join(equipe)}<br>
                   <strong>1.8 Unidade correicionada:</strong> {u_sel}<br>
                   <strong>1.9 Atribuições:</strong> {atrib}<br>
                   <strong>1.10 Municípios de atuação:</strong> {muni}<br>
                   <strong>1.11 Número de Promotorias:</strong> {npjs}<br>
                   <strong>1.12 Endereço:</strong> {end}<br>
                  </div>      
                 <div style="{style_titulo}">2 - EM RELAÇÃO AO PROMOTOR DE JUSTIÇA</div>
                   <div style="margin-top:5px; font-size:13pt;">
                       <strong>2.1 Promotor(a) de Justiça correicionado(a):</strong> {p_sel}<br>
                       <div style="text-align: justify;"><strong>2.2 Lotações registradas no Sistema Atena:</strong> {hist_atena.replace('\n', ', ')}</div><br>
                       <strong>2.3 Data de início do exercício na Promotoria de Justiça correicionada:</strong> {dados_f.get(data_pj_col, 'N/I') if data_pj_col else 'N/I'}
                 </div>
                   <div style="margin-top:8px; font-size:12pt; font-style: italic; color: #555; text-align: justify;">
                      Nota: O termo "Lotações" foi utilizado para se referir ao histórico de lançamentos no Sistema Eletrônico Atena, em que o(a) Promotor(a) de Justiça possui algum registro.
                 </div>

                 <div style="{style_titulo}">3 - ATENDIMENTOS REALIZADOS</div>
                   <table style="width:100%; border-collapse: collapse; margin-top: 5px; font-family: Arial; font-size: 13pt;">
                     <tr style="background-color: #D2D2D2; font-weight: bold; text-align: center;">
                     <td style="border: 1px solid #000; padding: 5px; width: 33%;">Total de Atendimentos no Período (TA)</td>
                     <td style="border: 1px solid #000; padding: 5px; width: 33%;">Total de Atendimentos que permaneceram ou permanecem aguardando providências (A.FP)</td>
                     <td style="border: 1px solid #000; padding: 5px; width: 34%;">Taxa de Acolhimento</td>
                 </tr>
                     <tr style="text-align: center; font-size: 15pt; font-weight: bold;">
                     <td style="border: 1px solid #000; padding: 10px;">{val_ta}</td>
                     <td style="border: 1px solid #000; padding: 10px;">{val_afp}</td>
                     <td style="border: 1px solid #000; padding: 10px;">{val_tx}</td>
                 </tr>
            </table>

                <div style="{style_titulo}">4 - EM RELAÇÃO AOS AUTOS JUDICIAIS</div>
                <div style="{style_titulo}">4.1 - INDICADORES DE REGULARIDADE EM AUTOS JUDICIAIS</div>
                {html_gj}
                <div style="{style_texto}; margin-top: 10px;">
                Pela Figura 4.1, verifica-se que a promotoria em questão apresenta atualmente uma taxa de regularidade judicial de <strong>{taxa_reg_jud}%</strong>, ou seja, para um total atual de <strong> {total_jud}</strong> autos judiciais em posse, temos <strong> {atraso_jud}</strong> fora do prazo regular. 
                </div>
                {formatar_tabela_html_v3(df_fj_u, 'classe', '4.2 - LEVANTAMENTO DE AUTOS JUDICIAIS AGUARDANDO PARECER HÁ MAIS DE 40 DIAS', mostrar_prazo=True)}
                <div style="{style_texto}; margin-top:10px;">não foram encontrados autos judiciais nessa condição</div>

                <div style="{style_titulo}">5 - EM RELAÇÃO AOS AUTOS EXTRAJUDICIAIS</div>
                <div style="{style_titulo}">5.1 - INDICADORES DE REGULARIDADE EM AUTOS EXTRAJUDICIAIS</div>
                {html_ge}
                <div style="{style_texto}; margin-top:10px;">
                Pela Figura 5.1, verifica-se que a promotoria em questão apresenta atualmente uma taxa de regularidade extrajudicial de <strong>{taxa_reg_extr}%</strong>, ou seja, para um total atual de <strong> {total_extr}</strong> autos extrajudiciais em posse, temos <strong> {atraso_extr}</strong> fora do prazo regular.
                </div>
                {formatar_tabela_html_v3(df_fe_u, 'classe_completa', '5.2 - LEVANTAMENTO DE AUTOS EXTRAJUDICIAIS COM PRAZO PARA CONCLUSÃO EXTRAPOLADO', mostrar_prazo=True, mostrar_referencia=True)}
                {'''<div style="margin-top:8px; font-size:12pt; font-style: italic; color: #555; text-align: justify;">
                    Nota: A data de referência corresponde ao marco temporal utilizado para a contagem, considerada a natureza da classe e a condição dos autos no momento da extração dos dados. Tal parâmetro pode variar conforme o caso, adotando-se, conforme aplicável, a data da última posse, data de instauração do procedimento ou a data da última prorrogação.
                </div>''' if not df_fe_u.empty else ''}
                <div style="{style_texto}; margin-top:10px;">{txt_pendencia_ext if not df_fe_u.empty else "Não foram encontrados autos extrajudiciais com prazo para conclusão extrapolado."}</div>

                <div style="{style_titulo}">6 - DEMAIS OCORRÊNCIAS </div>
                {formatar_tabela_html_v3(df_613_u, 'classe_613', '6.1 Autos extrajudiciais há mais de 90 dias Sem impulso')}
                <div style="{style_texto}; margin-top:10px;">
                 Não foram identificados autos nessa condição. <br><br> Os procedimentos relacionados aguardavam análise e manifestação do Ministério Público há mais de 90 (noventa) dias, apesar de estarem providos com prorrogação do prazo para a conclusão. <br><br> Dessa forma, nos termos do artigo 28, parágrafo 2º, do Ato CGMP n. 113 de 2024, sugere-se ao Promotor de Justiça correcionado que
averigue se as diligências já foram cumpridas, impulsionando os procedimentos para evitar que ocasionalmente a tramitação dos autos
extrapole o prazo para a conclusão, caso ainda não o tenha feito.
                </div>
                {formatar_tabela_html_v3(df_614_u, 'DIAS_EM_POSSE', '6.2 - Atendimentos em andamento, desprovidos de autuação').replace('Classe / Descrição', 'Dias em Posse')}
                <div style="{style_texto}; margin-top:10px;">
                Os atendimentos listados no subitem 6.2 permaneciam, na época da extração dos dados, aguardando análise e manifestação do Ministério Público acerca do respectivo encerramento ou da devida autuação no sistema Atena. <br><br>
                Destaca-se a necessidade de o Promotor de Justiça proceder à autuação ou ao encerramento eletrônico, uma vez que o recomendável é que os atendimentos sejam analisados tão logo realizados na Unidade.
                </div>
                {formatar_tabela_html_v3(df_615_u, 'classe_615', '6.3 INQUÉRITOS CIVIS PÚBLICOS, PROCEDIMENTOS PREPARATÓRIOS E PROCEDIMENTOS ADMINISTRATIVOS DE ACOMPANHAMENTO DE TAC, PROCEDIMENTO ADMINISTRATIVO DE ACOMPANHAMENTO DE CUMPRIMENTO DE ACORDO DE NÃO PERSECUÇÃO CÍVEL, ARQUIVADOS ELETRONICAMENTE, SEM REMESSA AO CSMP ', mostrar_referencia=True).replace('Data Ref.', 'Data de Arquivamento')}
               <div style="{style_texto}; margin-top:10px;">
               {txt_orienta_615 if not df_615_u.empty else "Não foram encontrados procedimentos arquivados e não remetidos ao CSMP."}
               </div>
               <div style="{style_titulo}">6.4 EM RELAÇÃO À TAXONOMIA</div>
                {formatar_tabela_html_v3(df_621_u, 'classe_621', f'6.4.1 -  Inquéritos Civis Públicos, Procedimentos Administrativos, Procedimentos Investigatórios Criminais, sem o movimento "Portaria"  (Total: {len(df_621_u)})')}
                {formatar_tabela_html_v3(df_622_u, 'classe_622', f'6.4.2 - Notícias de Fato com movimento "Portaria" (Total: {len(df_622_u)})')}
                {formatar_tabela_html_v3(df_623_u, 'classe_623', f'6.4.3 - Procedimentos Prorrogados sem o movimento "Prorrogação de Prazo de Investigação" (Total: {len(df_623_u)})')}
                <div style="{style_texto}; margin-top:10px;">
                  Não foram identificadas inconsistências <br><br> No que diz respeito à alimentação do sistema Atena, bem como ao atendimento das definições taxonômicas contidas nas Tabelas
Unificadas do Ministério Público, criadas pela Resolução CNMP nº 63/2010, de 1º de dezembro de 2010, verificou-se que os autos
relacionados contavam com inconsistências no lançamento de movimentos no sistema Atena. <br><br> Diante disso, sugere-se que os servidores da Promotoria de Justiça sejam devidamente instruídos a observar a correta alimentação do
sistema Atena, especialmente no tocante às definições taxonômicas previstas para o Ministério Público, uma vez que a exatidão
dessas informações impacta diretamente o levantamento estatístico da unidade ministerial e os indicadores de produtividade do
membro da Instituição.
                </div>
                <div style="{style_titulo}">6.5 PROCEDIMENTOS INVESTIGATÓRIOS COM MAIS DE TRÊS ANOS DE TRAMITAÇÃO</div>
                {formatar_tabela_html_v3(df_ic_3, 'classe_hist_completa', f'6.5.1 - Inquéritos Civis (Total: {len(df_ic_3)})')}

                {formatar_tabela_html_v3(df_pic_3, 'classe_hist_completa', f'6.5.2 - Procedimento Investigatório Criminal - PIC (Total: {len(df_pic_3)})')}
                <div style="{style_texto}; margin-top:10px;">
               Com o propósito de aferir o cumprimento das Recomendações nº 001 e nº 002, ambas datadas de 6 de junho de 2025 e oriundas desta
               Corregedoria-Geral (Recomendações Genéricas nº 2025005860909 e nº 2025005862512), foram arrolados os Inquéritos Civis (IC) e os
               Procedimentos Investigatórios Criminais (PIC-MP) com tramitação superior a 3 (três) anos na respectiva Promotoria de Justiça. <br><br> Não foram identificados procedimentos nessa condição <br><br> Assim, identificou-se um total de {len(df_ic_3)} Inquéritos Civis Públicos e {len(df_pic_3)} Procedimentos Investigatórios Criminais em
tramitação há mais de 3 (três) anos, todos devidamente relacionados nos subitens 6.5.1 e 6.5.2 do presente relatório. <br><br> Ante as constatações mencionadas, não obstante o caráter preliminar deste relatório, destaca-se a necessidade de o Promotor de Justiça
envidar esforços para o encerramento da investigação instaurada no inquérito civil/procedimento investigatório criminal, mencionado no
item 6, subitens 6.5.1 e 6.5.2, deste relatório. <br><br> Na hipótese de ser necessária a manutenção da investigação, deverá ser apresentada fundamentação expressa, devidamente justificada
nos autos dos respectivos procedimentos, demonstrando a imprescindibilidade de sua continuidade e a utilidade dos resultados
esperados das diligências em curso, em conformidade com as Recomendações nº 2025005860909 e nº 2025005862512, ambas
expedidas pela Corregedoria-Geral do Ministério Público do Estado de Goiás.
                </div>
               <div style="{style_titulo}">7 - RELAÇÃO DE UNIDADES A SEREM INSPECIONADAS E A SITUAÇÃO DAS VISITAS </div>
                {html_tabela_7 if tem_atribuicao and df_visitas_u is not None and not df_visitas_u.empty else f'<div style="{style_texto}">{txt_inspecao}</div>'}
                <div style="{style_titulo}">8 - RESIDÊNCIA FORA DA COMARCA </div>  
                <br><br><br>
                <div style="background:#44546A; color:white; padding:8px; font-weight:bold; text-align:center; margin-top:20px;">AVALIAÇÃO GERAL</div>
                <div style="{style_texto}; border:1px solid #000; padding:10px; background:#F9F9F9;">
                    {txt_av_1}<br><br><strong></strong> {txt_av_2}
                </div>
                <div style="margin-top:40px; text-align:justify; font-family: Arial; font-size: 13pt;">
                    <strong>CORREGEDORIA-GERAL DO MINISTÉRIO PÚBLICO,</strong> em Goiânia, datado e assinado eletronicamente.
                </div>

                <div style="margin-top:40px; text-align:center;">
                    <strong>{p_aux}</strong><br>{promotores_aux_map.get(p_aux, "")}
                </div>
            </div>
            """

            filename_html = f"Relatorio_{u_sel.replace(' ', '_')}_{d14.strftime('%d_%m_%Y')}.html"
            if is_batch:
                return html_final, pdf_bytes, filename_pdf, filename_html

           # 5. EXIBIÇÃO E BOTÃO DE CÓPIA
            with st.expander("📋 RELATÓRIO OFICIAL PARA COPIAR", expanded=True):
                # Botão Visual de Cópia via JS
                component_code = f"""
                <script>
                function copyToClipboard() {{
                    const text = `{html_final}`;
                    navigator.clipboard.writeText(text).then(() => {{
                        alert("Código HTML copiado com sucesso!");
                    }});
                }}
                function downloadHTML() {{
                    const text = `{html_final}`;
                    const blob = new Blob([text], {{ type: 'text/html;charset=utf-8' }});
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = '{filename_html}';
                    document.body.appendChild(a);
                    a.click();
                    document.body.removeChild(a);
                    URL.revokeObjectURL(url);
                }}
                </script>
                <div style="display: flex; gap: 10px; margin-bottom: 10px;">
                    <button onclick="copyToClipboard()" style="
                        background-color: #004a99;
                        color: white;
                        border: none;
                        padding: 10px 20px;
                        border-radius: 5px;
                        cursor: pointer;
                        font-weight: bold;
                    ">
                        📄 Copiar Código HTML do Relatório
                    </button>
                    <button onclick="downloadHTML()" style="
                        background-color: #28a745;
                        color: white;
                        border: none;
                        padding: 10px 20px;
                        border-radius: 5px;
                        cursor: pointer;
                        font-weight: bold;
                    ">
                        ⬇️ Baixar Arquivo HTML
                    </button>
                </div>
                """
                st.components.v1.html(component_code, height=60)

                # Preview Visual
                st.components.v1.html(html_final, height=1200, scrolling=True)

            st.success("✅ Relatório e PDF gerados com sucesso!")
            st.download_button("📥 Baixar PDF Original", data=pdf_bytes, file_name=filename_pdf, mime="application/pdf")
            return html_final, pdf_bytes, filename_pdf, filename_html

        except Exception as e:
            st.error(f"Erro ao processar arquivos finais: {e}")   
            return None, None, None, None

    st.markdown("### 📄 Geração de Relatórios Correcionais")
    col1, col2 = st.columns(2)
    with col1:
        btn_single = st.button("🚀 Gerar Relatório Preliminar Completo", use_container_width=True)
    with col2:
        btn_batch = st.button("📦 Gerar Relatórios da Comarca (ZIP)", use_container_width=True)

    if btn_single:
        with st.spinner("Gerando relatório e gráficos..."):
            gerar_html_pdf(p_sel, u_sel, is_batch=False)

    if btn_batch:
        with st.spinner("Processando todos os membros da comarca... Isso pode levar alguns minutos."):
            import io, zipfile
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                unique_combinations = df_form[[col_nome, col_unid]].drop_duplicates()
                for _, row in unique_combinations.iterrows():
                    p = row[col_nome]
                    u = row[col_unid]
                    h, p_bytes, f_pdf, f_html = gerar_html_pdf(p, u, is_batch=True)
                    if h and f_html:
                        zip_file.writestr(f_html, h)
            
            st.success("✅ Todos os relatórios foram gerados com sucesso!")
            st.download_button("📥 Baixar Todos (ZIP)", data=zip_buffer.getvalue(), file_name=f"Relatorios_{d14.strftime('%d_%m_%Y')}.zip", mime="application/zip")

# --- FECHAMENTO DO BLOCO PRINCIPAL ---
else:
    st.error("Arquivos de base (CSV/XLSX) não localizados na pasta do projeto.")
