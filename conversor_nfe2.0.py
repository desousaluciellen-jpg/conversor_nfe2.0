import streamlit as st
import streamlit.components.v1 as components
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
import io
import zipfile
import pandas as pd
import plotly.express as px
import base64
import requests  # NOVO: Biblioteca para buscar dados na internet

# ==========================================
# 1. FUNÇÕES DE APOIO E FORMATAÇÃO
# ==========================================

def format_moeda_br(valor):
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
            
            # --- NOVO: BUSCA INTELIGENTE DO EMITENTE VIA API DA RECEITA FEDERAL ---
            if not emitente:
                cnpj_bruto = str(row.get('CnpjEmitente') or '')
                cnpj_limpo = ''.join(filter(str.isdigit, cnpj_bruto))
                
                if cnpj_limpo:
                    try:
                        # Bate na BrasilAPI (rápida, oficial e gratuita)
                        resp = requests.get(f"https://brasilapi.com.br/api/cnpj/v1/{cnpj_limpo}", timeout=5)
                        if resp.status_code == 200:
                            dados_rf = resp.json()
                            emitente = {
                                'cnpj': cnpj_bruto,
                                'razao': dados_rf.get('razao_social', 'Não informado'),
                                'fantasia': dados_rf.get('nome_fantasia') or dados_rf.get('razao_social', ''),
                                'ie': str(row.get('InscricaoEstadualEmitente') or ''), # IE não vem na BrasilAPI básica
                                'logradouro': dados_rf.get('logradouro', 'Rua não informada'),
                                'numero': dados_rf.get('numero', 'S/N'),
                                'bairro': dados_rf.get('bairro', 'Bairro não informado'),
                                'cMun': str(dados_rf.get('codigo_municipio_ibge') or '4209102'),
                                'xMun': dados_rf.get('municipio', 'Joinville'),
                                'uf': dados_rf.get('uf', 'SC'),
                                'cep': str(dados_rf.get('cep', '')).replace('.', '').replace('-', ''),
                                'fone': str(dados_rf.get('ddd_telefone_1', '')),
                                'crt': str(row.get('CrtEmitente') or '1')
                            }
                    except Exception as e:
                        pass # Se der erro de internet ou timeout, ignora e usa o fallback abaixo
                
                # FALLBACK: Se não tinha CNPJ ou se a API falhou (sem internet), puxa da planilha mesmo
                if not emitente:
                    emitente = {
                        'cnpj': cnpj_bruto,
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
            # ----------------------------------------------------------------------

            if chave not in notas:
                notas[chave] = {'serie':None,'numero':None,'dataEmissao':None,'cnpjEmitente':None,'itens':[]}
            notas[chave].update({
                'serie': row.get('SerieDocumento'),
                'numero': row.get('NumeroDocumento'),
                'dataEmissao': row.get('DataEmissaoNfe'),
                'cnpjEmitente': emitente['cnpj'] # Garante o CNPJ validado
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
    xml_str = f'''<?xml version="1.0" encoding="utf-8"?><nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe xmlns="http://www.portalfiscal.inf.br/nfe"><infNFe Id="NFe{chave}" versao="4.00"><ide><cUF>{cUF}</cUF><cNF>{str(nota['numero']).zfill(8)}</cNF><natOp>VENDA DE MERCADORIAS</natOp><mod>65</mod><serie>{nota['serie']}</serie><nNF>{nota['numero']}</nNF><dhEmi>{data_str}T20:10:12-03:00</dhEmi><tpNF>1</tpNF><idDest>1</idDest><cMunFG>{emit['cMun']}</cMunFG><tpImp>4</tpImp><tpEmis>1</tpEmis><cDV>6</cDV><tpAmb>1</tpAmb><finNFe>1</finNFe><indFinal>1</indFinal><indPres>1</indPres><procEmi>0</procEmi><verProc>1.00</verProc></ide><emit><CNPJ>{emit['cnpj'].replace(".","").replace("/","").replace("-","")}</CNPJ><xNome>{emit['razao']}</xNome><xFant>{emit['fantasia']}</xFant><enderEmit><xLgr>{emit['logradouro']}</xLgr><nro>{emit['numero']}</nro><xBairro>{emit['bairro']}</xBairro><cMun>{emit['cMun']}</cMun><xMun>{emit['xMun']}</xMun><UF>{emit['uf']}</UF><CEP>{emit['cep']}</CEP><cPais>1058</cPais><xPais>BRASIL</xPais><fone>{emit['fone']}</fone></enderEmit><IE>{emit['ie']}</IE><CRT>{emit['crt']}</CRT></emit>'''
    t_prod=t_frete=t_seg=t_desc=t_outro=0
    for idx,item in enumerate(nota['itens'],1):
        t_prod+=item['valorTotal']; t_frete+=item.get('valorFrete',0); t_seg+=item.get('valorSeguro',0); t_desc+=item.get('valorDesconto',0); t_outro+=item.get('valorOutras',0)
        icms_tag=item.get('icmsTag','ICMSSN500')
        icms_xml = f'<ICMS><{icms_tag}><orig>0</orig><CSOSN>{"102" if icms_tag=="ICMSSN102" else "500"}</CSOSN></{icms_tag}></ICMS>'
        prod_xml=f'''<prod><cProd>{item['codigo']}</cProd><cEAN>SEM GTIN</cEAN><xProd>{item['descricao']}</xProd><NCM>{item['ncm']}</NCM><CFOP>{item['cfop']}</CFOP><uCom>UN</uCom><qCom>{item['quantidade']:.2f}</qCom><vUnCom>{item['valorUnitario']:.2f}</vUnCom><vProd>{item['valorTotal']:.2f}</vProd><cEANTrib>SEM GTIN</cEANTrib><uTrib>UN</uTrib><qTrib>{item['quantidade']:.2f}</qTrib><vUnTrib>{item['valorUnitario']:.2f}</vUnTrib>'''
        if item.get('valorFrete',0)>0: prod_xml+=f'''<vFrete>{item['valorFrete']:.2f}</vFrete>'''
        if item.get('valorSeguro',0)>0: prod_xml+=f'''<vSeg>{item['valorSeguro']:.2f}</vSeg>'''
        if item.get('valorDesconto',0)>0: prod_xml+=f'''<vDesc>{item['valorDesconto']:.2f}</vDesc>'''
        if item.get('valorOutras',0)>0: prod_xml+=f'''<vOutro>{item['valorOutras']:.2f}</vOutro>'''
        prod_xml+='''<indTot>1</indTot></prod>'''
        xml_str+=f'''<det nItem="{idx}">{prod_xml}<imposto>{icms_xml}<PIS><PISNT><CST>04</CST></PISNT></PIS><COFINS><COFINSNT><CST>04</CST></COFINSNT></COFINS></imposto></det>'''
    vNF=t_prod+t_frete+t_seg+t_outro-t_desc
    xml_str+=f'''<total><ICMSTot><vBC>0.00</vBC><vICMS>0.00</vICMS><vProd>{t_prod:.2f}</vProd><vFrete>{t_frete:.2f}</vFrete><vSeg>{t_seg:.2f}</vSeg><vDesc>{t_desc:.2f}</vDesc><vOutro>{t_outro:.2f}</vOutro><vNF>{vNF:.2f}</vNF></ICMSTot></total><transp><modFrete>9</modFrete></transp><pag><detPag><tPag>04</tPag><vPag>{vNF:.2f}</vPag></detPag></pag></infNFe></NFe></nfeProc>'''
    return xml_str

def gerar_html_danfe(chave, nota, emit):
    t_prod = sum(it['valorTotal'] for it in nota['itens'])
    t_desc = sum(it.get('valorDesconto', 0) for it in nota['itens'])
    v_liq = t_prod - t_desc
    
    linhas_itens = ""
    for it in nota['itens']:
        v_un = f"{it['valorUnitario']:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        v_tot = f"{it['valorTotal']:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        qtd = f"{it['quantidade']:,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")
        linhas_itens += f'''
        <tr>
            <td style="padding: 4px 0; max-width: 140px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">{it['codigo']} - {it['descricao']}</td>
            <td style="text-align: right; padding: 4px 0;">{qtd}</td>
            <td style="text-align: right; padding: 4px 0;">{v_un}</td>
            <td style="text-align: right; padding: 4px 0;">{v_tot}</td>
        </tr>
        '''
        
    html = f'''
    <div id="danfe" style="max-width: 320px; margin: 0 auto; padding: 20px; background: #FFFEFA; color: #000; font-family: 'Courier New', Courier, monospace; font-size: 11px; box-shadow: 0 4px 15px rgba(0,0,0,0.2); line-height: 1.3;">
        <div style="text-align: center; font-weight: bold; font-size: 14px; margin-bottom: 5px;">{emit['razao']}</div>
        <div style="text-align: center;">CNPJ: {emit['cnpj']}</div>
        <div style="text-align: center;">{emit['logradouro']}, {emit['numero']} - {emit['xMun']}/{emit['uf']}</div>
        <hr style="border: none; border-top: 1px dashed #000; margin: 10px 0;">
        <div style="text-align: center; font-weight: bold; font-size: 13px;">DANFE NFC-e</div>
        <div style="text-align: center; font-size: 10px;">Documento Auxiliar da Nota Fiscal de Consumidor Eletrônica</div>
        <hr style="border: none; border-top: 1px dashed #000; margin: 10px 0;">
        <table style="width: 100%; border-collapse: collapse; font-size: 10px;">
            <tr style="border-bottom: 1px dashed #000;">
                <th style="text-align:left; padding-bottom: 4px;">Descrição</th>
                <th style="text-align:right; padding-bottom: 4px;">Qtd</th>
                <th style="text-align:right; padding-bottom: 4px;">Vl. Un</th>
                <th style="text-align:right; padding-bottom: 4px;">Vl. Tot</th>
            </tr>
            {linhas_itens}
        </table>
        <hr style="border: none; border-top: 1px dashed #000; margin: 10px 0;">
        <div style="display: flex; justify-content: space-between;"><span>QTD TOTAL DE ITENS</span><span>{len(nota['itens'])}</span></div>
        <div style="display: flex; justify-content: space-between;"><span>VALOR TOTAL R$</span><span>{f"{t_prod:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")}</span></div>
        <div style="display: flex; justify-content: space-between;"><span>DESCONTOS R$</span><span>{f"{t_desc:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")}</span></div>
        <div style="display: flex; justify-content: space-between; font-weight: bold; font-size: 13px; margin-top: 5px;"><span>VALOR A PAGAR R$</span><span>{f"{v_liq:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")}</span></div>
        <hr style="border: none; border-top: 1px dashed #000; margin: 10px 0;">
        <div style="text-align: center; font-size: 10px;">
            Número: <strong>{nota['numero']}</strong> &nbsp;&nbsp; Série: <strong>{nota['serie']}</strong><br>
            Emissão: {nota['dataEmissao']}
        </div>
        <hr style="border: none; border-top: 1px dashed #000; margin: 10px 0;">
        <div style="text-align: center; font-size: 10px;">Consulte pela Chave de Acesso em<br>http://www.sefaz.sc.gov.br/nfce/consulta</div>
        <div style="text-align: center; font-weight: bold; font-size: 10px; word-wrap: break-word; margin-top: 5px; letter-spacing: 1px;">
            {chave}
        </div>
        <div style="text-align: center; margin-top: 25px;" class="no-print">
            <button onclick="window.print()" style="background-color: #3b82f6; color: white; border: none; padding: 10px 20px; border-radius: 6px; font-weight: bold; font-family: sans-serif; cursor: pointer; width: 100%; box-shadow: 0 2px 4px rgba(0,0,0,0.2);">
                🖨️ Imprimir / Salvar PDF
            </button>
            <p style="font-family: sans-serif; font-size: 9px; color: #666; margin-top: 8px;">Dica: No menu de impressão, escolha "Salvar como PDF".</p>
        </div>
    </div>
    <style>
        @media print {{
            body * {{ visibility: hidden; }}
            #danfe, #danfe * {{ visibility: visible; }}
            #danfe {{ position: absolute; left: 0; top: 0; width: 300px; box-shadow: none; padding: 0; margin: 0; }}
            .no-print {{ display: none !important; }}
        }}
    </style>
    '''
    return html

# ==========================================
# 2. INTERFACE WEB (LAYOUT POLIDO)
# ==========================================

st.set_page_config(page_title="Central XML Fiscal", page_icon="📄", layout="wide")

st.markdown("""
<style>
    [data-testid="stSidebar"] { background-color: #0f111a; border-right: 1px solid #1f2937; }
    
    .hero { 
        background: linear-gradient(to right, #1e293b, #0f172a); 
        border-left: 4px solid #3b82f6;
        padding: 1.5rem 2rem; 
        border-radius: 8px; 
        display: flex; 
        align-items: center; 
        gap: 1.5rem; 
        margin-bottom: 2rem; 
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
    }
    .hero h1 { font-size: 2rem; color: #f8fafc; font-weight: 600; margin: 0; padding: 0; line-height: 1.2; }
    .hero p { color: #94a3b8; font-size: 0.95rem; margin: 0; padding-top: 0.2rem; }

    .metric-card { 
        background-color: #1e293b; 
        border: 1px solid #334155; 
        padding: 1.5rem 1rem; 
        border-radius: 8px; 
        text-align: center; 
        box-shadow: 0 1px 3px 0 rgba(0, 0, 0, 0.1);
        display: flex;
        flex-direction: column;
        justify-content: center;
    }
    .metric-title { font-size: 0.75rem; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.05em; font-weight: 600; margin-bottom: 0.75rem; }
    .metric-value { font-size: 1.45rem; font-weight: 700; color: #38bdf8; white-space: nowrap; }

    .stTabs [data-baseweb="tab-list"] { gap: 2rem; border-bottom: 1px solid #334155; padding-bottom: 2px;}
    .stTabs [data-baseweb="tab"] { height: 3rem; color: #94a3b8; }
    .stTabs [aria-selected="true"] { color: #f8fafc !important; border-bottom-color: #38bdf8 !important; }
</style>
""", unsafe_allow_html=True)

# --- SIDEBAR: AÇÕES ---
with st.sidebar:
    st.title("⚙️ Ações")
    up = st.file_uploader("1. Importar Planilha SAT", type="xlsx")
    st.markdown("<br>", unsafe_allow_html=True)
    container_download = st.empty()

# --- PAINEL PRINCIPAL ---
if not up:
    st.info("👋 Olá! Por favor, importe uma planilha na barra lateral para começar a análise.")
else:
    with st.spinner("Estruturando base e buscando dados na Receita..."):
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
        
        try:
            with open("xml_icon.png","rb") as f: 
                icon_html = f'<img src="data:image/png;base64,{base64.b64encode(f.read()).decode()}" width="55" style="border-radius:8px;">'
        except: 
            icon_html = '<span style="font-size:45px">📄</span>'
            
        st.markdown(f'''
            <div class="hero">
                {icon_html}
                <div>
                    <h1>Central XML Fiscal</h1>
                    <p>Emitente: <strong>{emitente["razao"]}</strong> &nbsp;|&nbsp; CNPJ: <strong>{emitente["cnpj"]}</strong></p>
                </div>
            </div>
        ''', unsafe_allow_html=True)

        c1, c2, c3, c4 = st.columns(4)
        cards = [
            ("Quantidade de Notas", len(notas)),
            ("Valor Bruto", format_moeda_br(total_bruto)),
            ("Valor Desconto", format_moeda_br(total_desc)),
            ("Valor Líquido", format_moeda_br(total_liq))
        ]
        for col, (title, val) in zip([c1, c2, c3, c4], cards):
            col.markdown(f'<div class="metric-card"><div class="metric-title">{title}</div><div class="metric-value">{val}</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        tab1, tab2, tab3 = st.tabs(["📊 Dashboard Fiscal", "📋 Base Completa Extraída", "🖨️ Visualizador de Notas"])

        with tab1:
            resumo_cfop = df_full.groupby('CFOP').agg({'VALOR BRUTO': 'sum', 'DESCONTOS': 'sum', 'VALOR LÍQUIDO': 'sum', 'BC ICMS': 'sum', 'ICMS': 'sum'}).reset_index()

            col_a, col_b = st.columns([1.3, 1], gap="large")
            
            with col_a:
                st.markdown("<h4 style='margin-bottom: 1rem;'>Resumo por CFOP</h4>", unsafe_allow_html=True)
                df_view = resumo_cfop.copy()
                cols_fin = ['VALOR BRUTO', 'DESCONTOS', 'VALOR LÍQUIDO', 'BC ICMS', 'ICMS']
                for c in cols_fin:
                    df_view[c] = df_view[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
                st.dataframe(df_view, use_container_width=True, hide_index=True)
            
            with col_b:
                st.markdown("<h4 style='margin-bottom: 1rem; text-align: center;'>Representatividade CFOP</h4>", unsafe_allow_html=True)
                fig = px.pie(resumo_cfop, names='CFOP', values='VALOR LÍQUIDO', hole=0.4, color_discrete_sequence=px.colors.qualitative.Pastel)
                fig.update_layout(
                    paper_bgcolor='rgba(0,0,0,0)', 
                    plot_bgcolor='rgba(0,0,0,0)', 
                    font_color='white', 
                    margin=dict(t=10, b=10, l=10, r=10),
                    height=280
                )
                st.plotly_chart(fig, use_container_width=True)

            st.divider()
            st.subheader("🔎 Detalhamento por CFOP")
            cfop_selecionado = st.selectbox("Selecione um CFOP para ver as notas detalhadas:", ["SÓ UM MOMENTO..."] + list(resumo_cfop['CFOP'].unique()))

            if cfop_selecionado != "SÓ UM MOMENTO...":
                detalhe = df_full[df_full['CFOP'] == cfop_selecionado].copy()
                for c in cols_fin:
                    detalhe[c] = detalhe[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
                st.dataframe(detalhe, use_container_width=True, hide_index=True)

        with tab2:
            st.subheader("Detalhamento Geral de Itens")
            df_full_view = df_full.copy()
            for c in cols_fin:
                df_full_view[c] = df_full_view[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
            st.dataframe(df_full_view, use_container_width=True, hide_index=True)

        with tab3:
            st.subheader("Visualizador de Cupom Fiscal (DANFE NFC-e)")
            st.markdown("💡 **Dica de agilidade:** Clique na caixa abaixo e **digite o número da nota** para localizá-ela instantaneamente, ou clique na setinha para rolar a lista.")
            
            opcoes_notas = {
                f"{str(nt['numero']).zfill(6)} | Valor: R$ {sum(i['valorTotal'] for i in nt['itens']) - sum(i.get('valorDesconto',0) for i in nt['itens']):.2f}": ch 
                for ch, nt in notas.items()
            }
            
            col_search, _ = st.columns([1, 1])
            with col_search:
                nota_selecionada = st.selectbox("🔎 Digite ou selecione a Nota Fiscal:", ["Selecione..."] + sorted(list(opcoes_notas.keys())))
            
            if nota_selecionada != "Selecione...":
                chave_sel = opcoes_notas[nota_selecionada]
                nota_dados = notas[chave_sel]
                
                html_danfe = gerar_html_danfe(chave_sel, nota_dados, emitente)
                components.html(html_danfe, height=800, scrolling=True)

        # --- EXPORTAÇÃO EXCEL ---
        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine='openpyxl') as writer:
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
        
        with container_download:
            st.download_button("⬇️ BAIXAR PACOTE XML + EXCEL", zip_buf.getvalue(), f"Fiscal_{datetime.now():%d%m%Y}.zip", type="primary", use_container_width=True)
