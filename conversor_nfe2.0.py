import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
import io
import zipfile
import pandas as pd
import plotly.express as px
import base64

# ==========================================
# 1. FUNÇÕES DE APOIO E FORMATAÇÃO
# ==========================================

def format_moeda_br(valor):
    """Formata um float para o padrão de moeda brasileiro: 1.234,56"""
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def to_float(v):
    if pd.isna(v) or v == '': return 0.0
    if isinstance(v, (int, float)): return float(v)
    try: 
        return float(str(v).strip().replace('.', '').replace(',', '.'))
    except (ValueError, TypeError): 
        return 0.0

@st.cache_data(show_spinner=False)
def extrair_dados_planilha(arquivo_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(arquivo_bytes))
    ws = wb.active
    headers = [ws.cell(1,c).value for c in range(1, ws.max_column+1)]
    notas, emitente = {}, {}
    
    for r in range(2, ws.max_row+1):
        row = {h: ws.cell(r,c).value for c,h in enumerate(headers,1)}
        chave = row.get('ChaveAcesso')
        if chave and row.get('DescricaoProduto'):
            if not emitente:
                emitente = {
                    'cnpj': str(row.get('CnpjEmitente') or ''),
                    'razao': str(row.get('RazaoSocialEmitente') or 'Não informado'),
                    'fantasia': str(row.get('NomeFantasiaEmitente') or row.get('RazaoSocialEmitente') or ''),
                    'ie': str(row.get('InscricaoEstadualEmitente') or ''),
                    'logradouro': str(row.get('LogradouroEmitente') or 'Rua não informada'),
                    'numero': str(row.get('NumeroEmitente') or 'S/N'),
                    'bairro': str(row.get('BairroEmitente') or 'Bairro não informado'),
                    'cMun': str(row.get('CodigoMunicipioEmitente') or '4209102'),
                    'xMun': str(row.get('MunicipioEmitente') or 'Joinville'),
                    'uf': str(row.get('UfEmitente') or 'SC'),
                    'cep': str(row.get('CepEmitente') or ''),
                    'fone': str(row.get('TelefoneEmitente') or ''),
                    'crt': str(row.get('CrtEmitente') or '1')
                }
            if chave not in notas:
                notas[chave] = {'serie':None,'numero':None,'dataEmissao':None,'cnpjEmitente':None,'itens':[]}
            notas[chave].update({
                'serie': row.get('SerieDocumento'),
                'numero': row.get('NumeroDocumento'),
                'dataEmissao': row.get('DataEmissaoNfe'),
                'cnpjEmitente': row.get('CnpjEmitente')
            })
            notas[chave]['itens'].append({
                'codigo':row.get('Produto'),'descricao':row.get('DescricaoProduto'),'ncm':row.get('NcmProduto'),'cfop':row.get('CfopProduto'),
                'quantidade':to_float(row.get('QuantidadeUnidadeComercial')),'valorUnitario':to_float(row.get('ValorUnitarioComercial')),
                'valorTotal':to_float(row.get('ValorTotalProduto')),'valorFrete':to_float(row.get('ValorFrete')),'valorSeguro':to_float(row.get('ValorSeguro')),
                'valorDesconto':to_float(row.get('ValorDesconto')),'valorOutras':to_float(row.get('ValorOutrasDespesas')),
                'valorIcmsBc':to_float(row.get('ValorIcmsBc')),'valorIcms':to_float(row.get('ValorIcms')),
                'icmsTag':row.get('TipoIcmsTag'),'icmsTributacao':row.get('IcmsTributacao')
            })
    return notas, emitente

def gerar_xml(chave, nota, emit):
    data = nota['dataEmissao']
    data_str = data.strftime('%Y-%m-%d') if isinstance(data, datetime) else str(data)[:10]
    cUF = emit['cMun'][:2] if emit['cMun'] else '42'
    xml_str = f'''<?xml version="1.0" encoding="utf-8"?><nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe xmlns="http://www.portalfiscal.inf.br/nfe"><infNFe Id="NFe{chave}" versao="4.00"><ide><cUF>{cUF}</cUF><cNF>{str(nota['numero']).zfill(8)}</cNF><natOp>VENDA DE MERCADORIAS</natOp><mod>65</mod><serie>{nota['serie']}</serie><nNF>{nota['numero']}</nNF><dhEmi>{data_str}T20:10:12-03:00</dhEmi><tpNF>1</tpNF><idDest>1</idDest><cMunFG>{emit['cMun']}</cMunFG><tpImp>4</tpImp><tpEmis>1</tpEmis><cDV>6</cDV><tpAmb>1</tpAmb><finNFe>1</finNFe><indFinal>1</indFinal><indPres>1</indPres><procEmi>0</procEmi><verProc>1.00</verProc></ide><emit><CNPJ>{emit['cnpj']}</CNPJ><xNome>{emit['razao']}</xNome><xFant>{emit['fantasia']}</xFant><enderEmit><xLgr>{emit['logradouro']}</xLgr><nro>{emit['numero']}</nro><xBairro>{emit['bairro']}</xBairro><cMun>{emit['cMun']}</cMun><xMun>{emit['xMun']}</xMun><UF>{emit['uf']}</UF><CEP>{emit['cep']}</CEP><cPais>1058</cPais><xPais>BRASIL</xPais><fone>{emit['fone']}</fone></enderEmit><IE>{emit['ie']}</IE><CRT>{emit['crt']}</CRT></emit>'''
    t_prod=t_frete=t_seg=t_desc=t_outro=0
    for idx,item in enumerate(nota['itens'],1):
        t_prod+=item['valorTotal']; t_frete+=item.get('valorFrete',0); t_seg+=item.get('valorSeguro',0); t_desc+=item.get('valorDesconto',0); t_outro+=item.get('valorOutras',0)
        icms_tag=item.get('icmsTag','ICMSSN500')
        icms_xml = f'<ICMS><{icms_tag}><orig>0</orig><CSOSN>{"102" if icms_tag=="ICMSSN102" else "500"}</CSOSN></{icms_tag}></ICMS>'
        prod_xml=f'''<prod><cProd>{item['codigo']}</cProd><cEAN>SEM GTIN</cEAN><xProd>{item['descricao']}</xProd><NCM>{item['ncm']}</NCM><CFOP>{item['cfop']}</CFOP><uCom>UN</uCom><qCom>{item['quantidade']:.2f}</qCom><vUnCom>{item['valorUnitario']:.2f}</vUnCom><vProd>{item['valorTotal']:.2f}</vProd><cEANTrib>SEM GTIN</cEANTrib><uTrib>UN</uTrib><qTrib>{item['quantidade']:.2f}</qTrib><vUnTrib>{item['valorUnitario']:.2f}</vUnTrib>'''
        if item.get('valorFrete',0)>0: prod_xml+=f'''<vFrete>{item['valorFrete']:.2f}</vFrete>'''
        if item.get('valorDesconto',0)>0: prod_xml+=f'''<vDesc>{item['valorDesconto']:.2f}</vDesc>'''
        prod_xml+='''<indTot>1</indTot></prod>'''
        xml_str+=f'''<det nItem="{idx}">{prod_xml}<imposto>{icms_xml}<PIS><PISNT><CST>04</CST></PISNT></PIS><COFINS><COFINSNT><CST>04</CST></COFINSNT></COFINS></imposto></det>'''
    vNF=t_prod+t_frete+t_seg+t_outro-t_desc
    xml_str+=f'''<total><ICMSTot><vBC>0.00</vBC><vICMS>0.00</vICMS><vProd>{t_prod:.2f}</vProd><vFrete>{t_frete:.2f}</vFrete><vSeg>{t_seg:.2f}</vSeg><vDesc>{t_desc:.2f}</vDesc><vOutro>{t_outro:.2f}</vOutro><vNF>{vNF:.2f}</vNF></ICMSTot></total><transp><modFrete>9</modFrete></transp><pag><detPag><tPag>04</tPag><vPag>{vNF:.2f}</vPag></detPag></pag></infNFe></NFe></nfeProc>'''
    return xml_str


# ==========================================
# 2. INTERFACE WEB (LAYOUT SAAS PROFISSIONAL)
# ==========================================

st.set_page_config(page_title="Central XML Fiscal", page_icon="📄", layout="wide")

# CSS Customizado Minimalista
st.markdown("""
<style>
    /* Oculta os menus e headers padrão do Streamlit para tela limpa */
    #MainMenu {visibility: hidden;}
    header {visibility: hidden;}
    
    [data-testid="stSidebar"] { background-color: #0E1117; border-right: 1px solid #262730; }
    
    /* Layout Header Minimalista */
    .header-container { display: flex; align-items: center; gap: 15px; margin-bottom: 5px; }
    .header-title { font-size: 2.2rem; font-weight: 700; color: #FAFAFA; margin: 0; letter-spacing: -0.5px;}
    .header-subtitle { color: #888; font-size: 1rem; margin-top: 0px; margin-bottom: 30px; border-bottom: 1px solid #262730; padding-bottom: 20px;}
    
    /* Indicadores KPI Elegantes (Sem Caixas) */
    .kpi-row { display: flex; gap: 40px; margin-bottom: 35px; }
    .kpi-item { display: flex; flex-direction: column; border-left: 3px solid #3b82f6; padding-left: 15px; }
    .kpi-label { font-size: 0.85rem; color: #888; text-transform: uppercase; font-weight: 600; letter-spacing: 0.5px; margin-bottom: 5px;}
    .kpi-value { font-size: 1.8rem; font-weight: 700; color: #FAFAFA; }
    
    /* Menu Lateral Customizado */
    .menu-label { font-size: 0.9rem; color: #888; text-transform: uppercase; font-weight: bold; margin-bottom: 10px; margin-top: 20px; letter-spacing: 1px;}
    
    hr { border-color: #262730; }
</style>
""", unsafe_allow_html=True)

# Tenta carregar o ícone localmente e converte para imagem HTML
try:
    with open("xml_icon.png", "rb") as f:
        icon_b64 = base64.b64encode(f.read()).decode()
        icon_html = f'<img src="data:image/png;base64,{icon_b64}" width="40" style="border-radius: 4px;">'
except:
    icon_html = '<span style="font-size: 35px;">📄</span>'


# --- NAVEGAÇÃO E AÇÕES (SIDEBAR) ---
with st.sidebar:
    st.markdown('<div class="menu-label">Navegação do Sistema</div>', unsafe_allow_html=True)
    
    # Substitui as abas por um rádio menu profissional
    menu_selecionado = st.radio(
        "Menu",
        options=["📊 Dashboard Analítico", "📋 Base de Dados Completa"],
        label_visibility="collapsed"
    )
    
    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown('<div class="menu-label">Entrada de Dados</div>', unsafe_allow_html=True)
    up = st.file_uploader("Importar Planilha SAT", type="xlsx", label_visibility="collapsed")
    
    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown('<div class="menu-label">Exportação</div>', unsafe_allow_html=True)
    container_download = st.empty()


# --- PAINEL PRINCIPAL ---
if not up:
    st.markdown(f'''
        <div class="header-container">
            {icon_html}
            <h1 class="header-title">Central XML Fiscal</h1>
        </div>
        <p style="color: #888;">Aguardando o envio da planilha no menu lateral para iniciar a análise.</p>
    ''', unsafe_allow_html=True)
else:
    with st.spinner("Estruturando base de dados..."):
        notas, emitente = extrair_dados_planilha(up.getvalue())
        
        lista_completa = []
        for chave, nota in notas.items():
            for it in nota['itens']:
                lista_completa.append({
                    'Chave': chave, 'Nº Nota': nota['numero'], 'CFOP': it['cfop'], 'Produto': it['descricao'],
                    'VALOR BRUTO': it['valorTotal'], 'DESCONTOS': it['valorDesconto'], 
                    'VALOR LÍQUIDO': it['valorTotal'] + it.get('valorFrete',0) - it['valorDesconto'],
                    'BC ICMS': it['valorIcmsBc'], 'ICMS': it['valorIcms']
                })
        df_full = pd.DataFrame(lista_completa)
        
        total_bruto = df_full['VALOR BRUTO'].sum()
        total_desc = df_full['DESCONTOS'].sum()
        total_liq = df_full['VALOR LÍQUIDO'].sum()
        
        # CABEÇALHO LIMPO E PROFISSIONAL COM ÍCONE
        st.markdown(f'''
            <div class="header-container">
                {icon_html}
                <h1 class="header-title">Central XML Fiscal</h1>
            </div>
            <div class="header-subtitle">
                <strong>Emitente:</strong> {emitente["razao"]} &nbsp;|&nbsp; <strong>CNPJ:</strong> {emitente["cnpj"]}
            </div>
        ''', unsafe_allow_html=True)

        # KPIs NOVO ESTILO (Sem caixas)
        st.markdown(f'''
            <div class="kpi-row">
                <div class="kpi-item"><span class="kpi-label">Notas</span><span class="kpi-value">{len(notas)}</span></div>
                <div class="kpi-item"><span class="kpi-label">Valor Bruto</span><span class="kpi-value">{format_moeda_br(total_bruto)}</span></div>
                <div class="kpi-item"><span class="kpi-label" style="color: #f87171;">Descontos</span><span class="kpi-value">{format_moeda_br(total_desc)}</span></div>
                <div class="kpi-item"><span class="kpi-label" style="color: #4ade80;">Valor Líquido</span><span class="kpi-value" style="color: #4ade80;">{format_moeda_br(total_liq)}</span></div>
            </div>
        ''', unsafe_allow_html=True)

        # LÓGICA DE NAVEGAÇÃO (Substituindo as Abas)
        if menu_selecionado == "📊 Dashboard Analítico":
            resumo_cfop = df_full.groupby('CFOP').agg({
                'VALOR BRUTO': 'sum', 'DESCONTOS': 'sum', 'VALOR LÍQUIDO': 'sum', 'BC ICMS': 'sum', 'ICMS': 'sum'
            }).reset_index()

            col_a, col_b = st.columns([1.5, 1], gap="large")
            
            with col_a:
                st.subheader("Resumo por CFOP")
                df_view = resumo_cfop.copy()
                cols_fin = ['VALOR BRUTO', 'DESCONTOS', 'VALOR LÍQUIDO', 'BC ICMS', 'ICMS']
                for c in cols_fin:
                    df_view[c] = df_view[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
                st.dataframe(df_view, use_container_width=True, hide_index=True)
            
            with col_b:
                st.subheader("Representatividade")
                fig = px.pie(resumo_cfop, names='CFOP', values='VALOR LÍQUIDO', hole=0.5, color_discrete_sequence=px.colors.qualitative.Prism)
                fig.update_layout(paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', font_color='white', margin=dict(t=0, b=0, l=0, r=0))
                st.plotly_chart(fig, use_container_width=True)

            st.divider()
            st.subheader("🔎 Auditoria por CFOP")
            cfop_selecionado = st.selectbox("Selecione um CFOP para analisar a base de notas correspondentes:", 
                                            ["Selecione..."] + list(resumo_cfop['CFOP'].unique()))

            if cfop_selecionado != "Selecione...":
                detalhe = df_full[df_full['CFOP'] == cfop_selecionado].copy()
                for c in cols_fin:
                    detalhe[c] = detalhe[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
                st.dataframe(detalhe, use_container_width=True, hide_index=True)

        elif menu_selecionado == "📋 Base de Dados Completa":
            st.subheader("Base Analítica Consolidada")
            df_full_view = df_full.copy()
            cols_fin = ['VALOR BRUTO', 'DESCONTOS', 'VALOR LÍQUIDO', 'BC ICMS', 'ICMS']
            for c in cols_fin:
                df_full_view[c] = df_full_view[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
            st.dataframe(df_full_view, use_container_width=True, hide_index=True)

        # --- EXPORTAÇÃO EXCEL (Mantida a estrutura profissional anterior) ---
        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine='openpyxl') as writer:
            resumo_cfop = df_full.groupby('CFOP').agg({'VALOR BRUTO': 'sum', 'DESCONTOS': 'sum', 'VALOR LÍQUIDO': 'sum', 'BC ICMS': 'sum', 'ICMS': 'sum'}).reset_index()
            resumo_cfop.to_excel(writer, sheet_name='Resumo', index=False)
            df_full.to_excel(writer, sheet_name='Base_Completa', index=False)
            workbook = writer.book
            h_fill, t_fill = PatternFill("solid", "1E3A8A"), PatternFill("solid", "F1F5F9")
            h_font, t_font = Font(color="FFFFFF", bold=True), Font(color="1E3A8A", bold=True)
            for sn in workbook.sheetnames:
                ws = workbook[sn]
                ws.sheet_view.showGridLines = False
                ws.insert_rows(1)
                ws['A1'] = "TOTAIS FILTRADOS (DINÂMICO):"
                ws['A1'].font = t_font
                ws['A1'].fill = t_fill
                for cell in ws["2:2"]: cell.fill, cell.font = h_fill, h_font
                for col in ws.columns:
                    l_col = get_column_letter(col[0].column)
                    h_name = str(ws[f"{l_col}2"].value)
                    if any(f in h_name for f in ['VALOR', 'DESCONTO', 'ICMS']):
                        ws[f"{l_col}1"] = f"=SUBTOTAL(9, {l_col}3:{l_col}{ws.max_row})"
                        ws[f"{l_col}1"].number_format = '"R$" #,##0.00'
                        ws[f"{l_col}1"].font, ws[f"{l_col}1"].fill = t_font, t_fill
                    ws.column_dimensions[l_col].width = 25
                ws.freeze_panes = "A3"
                ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"

        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as z:
            for ch, nt in notas.items(): z.writestr(f"xmls/NFe_{nt['numero']}.xml", gerar_xml(ch, nt, emitente))
            z.writestr("Relatorio_Fiscal.xlsx", excel_buf.getvalue())
        
        # Botão de download na sidebar
        with container_download:
            st.download_button("⬇️ BAIXAR PACOTE COMPLETO", zip_buf.getvalue(), f"Pacote_Fiscal_{datetime.now():%d%m%Y}.zip", type="primary", use_container_width=True)
