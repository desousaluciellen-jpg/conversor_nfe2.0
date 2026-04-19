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
import requests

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
        if not chave: continue
        
        doc_dest = str(row.get('CnpjDestinatario') or row.get('CpfDestinatario') or '')
        nome_dest = str(row.get('RazaoSocialDestinatario') or 'CONSUMIDOR FINAL')
        
        if not emitente:
            cnpj_limpo = ''.join(filter(str.isdigit, str(row.get('CnpjEmitente') or '')))
            try:
                resp = requests.get(f"https://brasilapi.com.br/api/cnpj/v1/{cnpj_limpo}", timeout=3)
                if resp.status_code == 200:
                    d = resp.json()
                    emitente = {
                        'cnpj': cnpj_limpo, 'razao': d.get('razao_social'), 'fantasia': d.get('nome_fantasia') or d.get('razao_social'),
                        'ie': str(row.get('InscricaoEstadualEmitente') or ''), 'logradouro': d.get('logradouro'),
                        'numero': d.get('numero'), 'bairro': d.get('bairro'), 'cMun': str(d.get('codigo_municipio_ibge')),
                        'xMun': d.get('municipio'), 'uf': d.get('uf'), 'cep': str(d.get('cep')), 'crt': str(row.get('CrtEmitente') or '1')
                    }
            except: pass
            if not emitente:
                emitente = {'cnpj': cnpj_limpo, 'razao': str(row.get('RazaoSocialEmitente')), 'ie': str(row.get('InscricaoEstadualEmitente')), 'uf': 'SC', 'cMun': '4209102', 'xMun': 'Joinville', 'crt': '1'}

        if chave not in notas:
            notas[chave] = {
                'serie': row.get('SerieDocumento'), 'numero': row.get('NumeroDocumento'),
                'dataEmissao': row.get('DataEmissaoNfe'), 'destinatario': {'doc': doc_dest, 'nome': nome_dest},
                'itens': []
            }
        
        notas[chave]['itens'].append({
            'codigo':row.get('Produto'), 'descricao':row.get('DescricaoProduto'), 'ncm':row.get('NcmProduto'), 'cfop':row.get('CfopProduto'),
            'quantidade':to_float(row.get('QuantidadeUnidadeComercial')), 'valorUnitario':to_float(row.get('ValorUnitarioComercial')),
            'valorTotal':to_float(row.get('ValorTotalProduto')), 'valorDesconto':to_float(row.get('ValorDesconto')),
            'bcIcms':to_float(row.get('ValorIcmsBc')), 'vIcms':to_float(row.get('ValorIcms'))
        })
    return notas, emitente

def gerar_xml_universal(chave, nota, emit, modelo="65"):
    data_str = nota['dataEmissao'].strftime('%Y-%m-%d') if isinstance(nota['dataEmissao'], datetime) else str(nota['dataEmissao'])[:10]
    
    dest_xml = ""
    if nota['destinatario']['doc']:
        doc_tag = "CNPJ" if len(nota['destinatario']['doc']) > 11 else "CPF"
        dest_xml = f"<dest><{doc_tag}>{nota['destinatario']['doc']}</{doc_tag}><xNome>{nota['destinatario']['nome']}</xNome></dest>"
    elif modelo == "55":
        dest_xml = f"<dest><CPF>00000000000</CPF><xNome>CONSUMIDOR</xNome></dest>"
        
    xml = f'''<?xml version="1.0" encoding="utf-8"?><nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe><infNFe Id="NFe{chave}" versao="4.00"><ide><cUF>42</cUF><mod>{modelo}</mod><serie>{nota['serie']}</serie><nNF>{nota['numero']}</nNF><dhEmi>{data_str}T10:00:00-03:00</dhEmi><tpNF>1</tpNF><cMunFG>{emit['cMun']}</cMunFG><tpAmb>1</tpAmb><finNFe>1</finNFe></ide><emit><CNPJ>{emit['cnpj']}</CNPJ><xNome>{emit['razao']}</xNome><enderEmit><xLgr>{emit.get('logradouro','Rua')}</xLgr><nro>{emit.get('numero','S/N')}</nro><cMun>{emit['cMun']}</cMun><xMun>{emit['xMun']}</xMun><UF>{emit['uf']}</UF></enderEmit><IE>{emit['ie']}</IE><CRT>{emit['crt']}</CRT></emit>{dest_xml}'''
    
    v_prod = v_desc = 0
    for idx, i in enumerate(nota['itens'], 1):
        v_prod += i['valorTotal']; v_desc += i['valorDesconto']
        xml += f'''<det nItem="{idx}"><prod><cProd>{i['codigo']}</cProd><xProd>{i['descricao']}</xProd><NCM>{i['ncm']}</NCM><CFOP>{i['cfop']}</CFOP><uCom>UN</uCom><qCom>{i['quantidade']:.2f}</qCom><vUnCom>{i['valorUnitario']:.2f}</vUnCom><vProd>{i['valorTotal']:.2f}</vProd><vDesc>{i['valorDesconto']:.2f}</vDesc><indTot>1</indTot></prod><imposto><ICMS><ICMSSN102><orig>0</orig><CSOSN>102</CSOSN></ICMSSN102></ICMS></imposto></det>'''
    
    xml += f'''<total><ICMSTot><vProd>{v_prod:.2f}</vProd><vDesc>{v_desc:.2f}</vDesc><vNF>{(v_prod-v_desc):.2f}</vNF></ICMSTot></total><transp><modFrete>9</modFrete></transp></infNFe></NFe></nfeProc>'''
    return xml

# --- RENDERIZADORES DE HTML ---

def gerar_html_danfe_nfce(chave, nota, emit):
    """Gera o HTML do Cupom Fiscal (Modelo 65)"""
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
        
    return f'''
    <div id="danfe" style="max-width: 320px; margin: 0 auto; padding: 20px; background: #FFFEFA; color: #000; font-family: 'Courier New', Courier, monospace; font-size: 11px; box-shadow: 0 4px 15px rgba(0,0,0,0.2); line-height: 1.3;">
        <div style="text-align: center; font-weight: bold; font-size: 14px; margin-bottom: 5px;">{emit['razao']}</div>
        <div style="text-align: center;">CNPJ: {emit['cnpj']}</div>
        <div style="text-align: center;">{emit.get('logradouro','Rua')}, {emit.get('numero','S/N')} - {emit['xMun']}/{emit['uf']}</div>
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
        <div style="text-align: center; font-size: 10px;">Número: <strong>{nota['numero']}</strong> &nbsp;&nbsp; Série: <strong>{nota['serie']}</strong></div>
        <hr style="border: none; border-top: 1px dashed #000; margin: 10px 0;">
        <div style="text-align: center; font-weight: bold; font-size: 10px; word-wrap: break-word; letter-spacing: 1px;">{chave}</div>
        <div style="text-align: center; margin-top: 25px;" class="no-print">
            <button onclick="window.print()" style="background-color: #3b82f6; color: white; border: none; padding: 10px 20px; border-radius: 6px; font-weight: bold; cursor: pointer; width: 100%;">🖨️ Imprimir / Salvar PDF</button>
        </div>
    </div>
    <style>@media print {{ body * {{ visibility: hidden; }} #danfe, #danfe * {{ visibility: visible; }} #danfe {{ position: absolute; left: 0; top: 0; width: 300px; box-shadow: none; padding: 0; margin: 0; }} .no-print {{ display: none !important; }} }}</style>
    '''

def gerar_html_danfe_nfe(chave, nota, emit):
    """Gera o HTML da NF-e (Modelo 55 - A4)"""
    v_bruto = sum(i['valorTotal'] for i in nota['itens'])
    v_desc = sum(i['valorDesconto'] for i in nota['itens'])
    v_liq = v_bruto - v_desc
    
    itens_html = "".join([f"<tr><td style='border:1px solid #000; padding:3px;'>{i['codigo']}</td><td style='border:1px solid #000; padding:3px;'>{i['descricao']}</td><td style='border:1px solid #000; padding:3px; text-align:center;'>{i['cfop']}</td><td style='border:1px solid #000; padding:3px; text-align:right;'>{i['quantidade']:.2f}</td><td style='border:1px solid #000; padding:3px; text-align:right;'>{format_moeda_br(i['valorTotal'])}</td></tr>" for i in nota['itens']])
    
    return f'''
    <div id="danfe" style="background:#fff; color:#000; font-family:Arial, sans-serif; padding:20px; width:800px; margin:auto; font-size:11px; border: 1px solid #ccc; box-shadow: 0 4px 15px rgba(0,0,0,0.2);">
        <div style="border:1px solid #000; padding:10px; margin-bottom:10px; display:flex; justify-content:space-between; align-items:center;">
            <div style="width: 40%;"><strong>{emit['razao']}</strong><br>{emit.get('logradouro','Rua')}, {emit.get('numero','S/N')}<br>{emit['xMun']} - {emit['uf']}<br>CNPJ: {emit['cnpj']}</div>
            <div style="width: 20%; text-align:center; border-left:1px solid #000; border-right:1px solid #000; padding:10px;"><strong>DANFE</strong><br>Documento Auxiliar da<br>Nota Fiscal Eletrônica<br><br><strong>Nº {nota['numero']}</strong><br>SÉRIE {nota['serie']}</div>
            <div style="width: 40%; padding-left:10px;"><strong>CHAVE DE ACESSO</strong><br><span style="font-size:12px; letter-spacing:1px;">{chave}</span><br><br>Consulta de autenticidade no portal nacional da NF-e</div>
        </div>
        
        <div style="font-weight:bold; margin-bottom:2px;">DESTINATÁRIO / REMETENTE</div>
        <div style="border:1px solid #000; display:flex; margin-bottom:10px;">
            <div style="flex:2; border-right:1px solid #000; padding:5px;">NOME / RAZÃO SOCIAL<br><strong>{nota['destinatario']['nome']}</strong></div>
            <div style="flex:1; padding:5px;">CNPJ / CPF<br><strong>{nota['destinatario']['doc']}</strong></div>
        </div>
        
        <div style="font-weight:bold; margin-bottom:2px;">CÁLCULO DO IMPOSTO</div>
        <div style="border:1px solid #000; display:flex; margin-bottom:10px; text-align:right;">
            <div style="flex:1; border-right:1px solid #000; padding:5px; text-align:left;">BASE DE CÁLCULO DO ICMS<br><strong>0,00</strong></div>
            <div style="flex:1; border-right:1px solid #000; padding:5px; text-align:left;">VALOR DO ICMS<br><strong>0,00</strong></div>
            <div style="flex:1; border-right:1px solid #000; padding:5px; text-align:left;">DESCONTOS<br><strong>{format_moeda_br(v_desc)}</strong></div>
            <div style="flex:1; padding:5px; text-align:left;">VALOR TOTAL DA NOTA<br><strong>{format_moeda_br(v_liq)}</strong></div>
        </div>
        
        <div style="font-weight:bold; margin-bottom:2px;">DADOS DOS PRODUTOS / SERVIÇOS</div>
        <table style="width:100%; border:1px solid #000; border-collapse:collapse; font-size:10px;">
            <tr style="background:#eee;">
                <th style="border:1px solid #000; padding:5px;">CÓDIGO</th>
                <th style="border:1px solid #000; padding:5px;">DESCRIÇÃO DO PRODUTO</th>
                <th style="border:1px solid #000; padding:5px;">CFOP</th>
                <th style="border:1px solid #000; padding:5px;">QTD</th>
                <th style="border:1px solid #000; padding:5px;">VLR TOTAL</th>
            </tr>
            {itens_html}
        </table>
        
        <div style="text-align:center; margin-top:20px;" class="no-print">
            <button onclick="window.print()" style="background-color: #3b82f6; color: white; border: none; padding:10px 20px; border-radius: 6px; font-weight: bold; cursor:pointer;">🖨️ Imprimir A4 / Salvar PDF</button>
        </div>
    </div>
    <style>@media print {{ body * {{ visibility: hidden; }} #danfe, #danfe * {{ visibility: visible; }} #danfe {{ position: absolute; left: 0; top: 0; width: 100%; border:none; box-shadow:none; margin:0; padding:0; }} .no-print {{ display: none !important; }} }}</style>
    '''


# ==========================================
# 2. INTERFACE WEB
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

with st.sidebar:
    st.title("⚙️ Configurações")
    modelo_selecionado = st.selectbox("Modelo de Emissão:", ["Modelo 65 (NFC-e Cupom)", "Modelo 55 (NF-e A4)"])
    st.divider()
    st.markdown("📥 **Importação**")
    up = st.file_uploader("Selecione a Planilha SAT", type="xlsx", label_visibility="collapsed")
    st.markdown("<br>", unsafe_allow_html=True)
    container_download = st.empty()

if not up:
    st.info("👋 Olá! Por favor, importe uma planilha na barra lateral para começar a análise.")
else:
    with st.spinner("Analisando dados e estruturando XMLs..."):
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
                fig.update_layout(paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', font_color='white', margin=dict(t=10, b=10, l=10, r=10), height=280)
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
            st.markdown(f"### Visualizador de Documento ({modelo_selecionado})")
            st.markdown("💡 **Dica de agilidade:** Clique na caixa abaixo e **digite o número da nota** para localizá-ela instantaneamente.")
            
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
                
                # --- CHAVEAMENTO DOS MOTORES DE HTML ---
                if "55" in modelo_selecionado:
                    html_render = gerar_html_danfe_nfe(chave_sel, nota_dados, emitente)
                else:
                    html_render = gerar_html_danfe_nfce(chave_sel, nota_dados, emitente)
                
                components.html(html_render, height=800, scrolling=True)

        # --- EXPORTAÇÃO (RESPEITANDO O MODELO SELECIONADO 55/65) ---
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
        mod_codigo = "55" if "55" in modelo_selecionado else "65"
        
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as z:
            for ch, nt in notas.items(): 
                z.writestr(f"xmls/NFe_{nt['numero']}.xml", gerar_xml_universal(ch, nt, emitente, modelo=mod_codigo))
            z.writestr("Relatorio_Fiscal.xlsx", excel_buf.getvalue())
        
        with container_download:
            st.download_button("⬇️ BAIXAR PACOTE XML + EXCEL", zip_buf.getvalue(), f"Pacote_{mod_codigo}_{datetime.now():%d%m%Y}.zip", type="primary", use_container_width=True)
