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
                    'ie': str(row.get('InscricaoEstadualEmitente') or ''),
                    'cMun': str(row.get('CodigoMunicipioEmitente') or '4209102'),
                    'xMun': str(row.get('MunicipioEmitente') or 'Joinville'),
                    'uf': str(row.get('UfEmitente') or 'SC'),
                    'crt': str(row.get('CrtEmitente') or '1')
                }
            if chave not in notas:
                notas[chave] = {'serie':None,'numero':None,'dataEmissao':None,'cnpjEmitente':None,'itens':[]}
            notas[chave].update({
                'serie': row.get('SerieDocumento'), 'numero': row.get('NumeroDocumento'), 
                'dataEmissao': row.get('DataEmissaoNfe'), 'cnpjEmitente': row.get('CnpjEmitente')
            })
            notas[chave]['itens'].append({
                'codigo':row.get('Produto'),'descricao':row.get('DescricaoProduto'),'ncm':row.get('NcmProduto'),'cfop':row.get('CfopProduto'),
                'quantidade':to_float(row.get('QuantidadeUnidadeComercial')),'valorUnitario':to_float(row.get('ValorUnitarioComercial')),
                'valorTotal':to_float(row.get('ValorTotalProduto')),'valorFrete':to_float(row.get('ValorFrete')),'valorSeguro':to_float(row.get('ValorSeguro')),
                'valorDesconto':to_float(row.get('ValorDesconto')),'valorIcmsBc':to_float(row.get('ValorIcmsBc')),'valorIcms':to_float(row.get('ValorIcms'))
            })
    return notas, emitente

def gerar_xml(chave, nota, emit):
    data = nota['dataEmissao']
    data_str = data.strftime('%Y-%m-%d') if isinstance(data, datetime) else str(data)[:10]
    cUF = emit['cMun'][:2] if emit['cMun'] else '42'
    xml_str = f'''<?xml version="1.0" encoding="utf-8"?><nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe xmlns="http://www.portalfiscal.inf.br/nfe"><infNFe Id="NFe{chave}" versao="4.00"><ide><cUF>{cUF}</cUF><cNF>{str(nota['numero']).zfill(8)}</cNF><natOp>VENDA DE MERCADORIAS</natOp><mod>65</mod><serie>{nota['serie']}</serie><nNF>{nota['numero']}</nNF><dhEmi>{data_str}T20:10:12-03:00</dhEmi><tpNF>1</tpNF><idDest>1</idDest><cMunFG>{emit['cMun']}</cMunFG><tpImp>4</tpImp><tpEmis>1</tpEmis><cDV>6</cDV><tpAmb>1</tpAmb><finNFe>1</finNFe><indFinal>1</indFinal><indPres>1</indPres><procEmi>0</procEmi><verProc>1.00</verProc></ide><emit><CNPJ>{emit['cnpj']}</CNPJ><xNome>{emit['razao']}</xNome><enderEmit><xLgr>Rua</xLgr><nro>S/N</nro><xBairro>Centro</xBairro><cMun>{emit['cMun']}</cMun><xMun>{emit['xMun']}</xMun><UF>{emit['uf']}</UF><CEP>00000000</CEP><cPais>1058</cPais><xPais>BRASIL</xPais></enderEmit><IE>{emit['ie']}</IE><CRT>{emit['crt']}</CRT></emit>'''
    t_prod=t_frete=t_desc=0
    for idx,item in enumerate(nota['itens'],1):
        t_prod+=item['valorTotal']; t_frete+=item.get('valorFrete',0); t_desc+=item.get('valorDesconto',0)
        prod_xml=f'''<prod><cProd>{item['codigo']}</cProd><cEAN>SEM GTIN</cEAN><xProd>{item['descricao']}</xProd><NCM>{item['ncm']}</NCM><CFOP>{item['cfop']}</CFOP><uCom>UN</uCom><qCom>{item['quantidade']:.2f}</qCom><vUnCom>{item['valorUnitario']:.2f}</vUnCom><vProd>{item['valorTotal']:.2f}</vProd><cEANTrib>SEM GTIN</cEANTrib><uTrib>UN</uTrib><qTrib>{item['quantidade']:.2f}</qTrib><vUnTrib>{item['valorUnitario']:.2f}</vUnTrib>'''
        if item.get('valorFrete',0)>0: prod_xml+=f'''<vFrete>{item['valorFrete']:.2f}</vFrete>'''
        if item.get('valorDesconto',0)>0: prod_xml+=f'''<vDesc>{item['valorDesconto']:.2f}</vDesc>'''
        prod_xml+='''<indTot>1</indTot></prod>'''
        xml_str+=f'''<det nItem="{idx}">{prod_xml}<imposto><ICMS><ICMSSN102><orig>0</orig><CSOSN>102</CSOSN></ICMSSN102></ICMS><PIS><PISNT><CST>04</CST></PISNT></PIS><COFINS><COFINSNT><CST>04</CST></COFINSNT></COFINS></imposto></det>'''
    vNF=t_prod+t_frete-t_desc
    xml_str+=f'''<total><ICMSTot><vBC>0.00</vBC><vICMS>0.00</vICMS><vProd>{t_prod:.2f}</vProd><vFrete>{t_frete:.2f}</vFrete><vSeg>0.00</vSeg><vDesc>{t_desc:.2f}</vDesc><vOutro>0.00</vOutro><vNF>{vNF:.2f}</vNF></ICMSTot></total><transp><modFrete>9</modFrete></transp><pag><detPag><tPag>04</tPag><vPag>{vNF:.2f}</vPag></detPag></pag></infNFe></NFe></nfeProc>'''
    return xml_str

# ==========================================
# 2. INTERFACE (ESTILO SHADCN/UI & REACT)
# ==========================================

st.set_page_config(page_title="Central XML Fiscal", page_icon="🧾", layout="wide", initial_sidebar_state="collapsed")

# CSS Emulando Tailwind + shadcn/ui
st.markdown("""
<style>
    /* Esconde o menu padrão e o header default para usar o nosso */
    #MainMenu {visibility: hidden;}
    header {visibility: hidden;}
    [data-testid="collapsedControl"] {display: none;}
    
    /* Variáveis baseadas no tema ativo do Streamlit */
    :root {
        --border-color: rgba(128, 128, 128, 0.2);
        --bg-card: var(--background-color);
        --text-muted: #71717a;
    }

    /* Container Principal */
    .block-container { padding-top: 1rem; padding-bottom: 2rem; max-width: 1200px; }

    /* Custom Top Header (Sticky) */
    .shad-header { display: flex; justify-content: space-between; align-items: center; padding-bottom: 1rem; border-bottom: 1px solid var(--border-color); margin-bottom: 2rem; }
    .shad-header-left { display: flex; align-items: center; gap: 0.75rem; }
    .shad-icon-box { display: flex; align-items: center; justify-content: center; height: 2.25rem; width: 2.25rem; border-radius: 0.5rem; background: linear-gradient(135deg, #2563eb, #3b82f6); color: white; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1); }
    .shad-title { font-size: 1.125rem; font-weight: 700; margin: 0; line-height: 1.2; }
    .shad-subtitle { font-size: 0.75rem; color: var(--text-muted); margin: 0; }

    /* Hero Section (Empty State) */
    .shad-hero { text-align: center; padding: 4rem 2rem; background: var(--secondary-background-color); border-radius: 1rem; border: 1px solid var(--border-color); margin-top: 2rem; }
    .shad-badge { display: inline-block; padding: 0.25rem 0.75rem; font-size: 0.75rem; font-weight: 500; border-radius: 9999px; background: rgba(128, 128, 128, 0.1); border: 1px solid var(--border-color); margin-bottom: 1rem; }
    .shad-hero h2 { font-size: 1.875rem; font-weight: 700; letter-spacing: -0.025em; margin-bottom: 0.75rem; }
    
    /* Emitente Bar (Building2 Card) */
    .shad-emitente-card { display: flex; align-items: center; gap: 1rem; padding: 1rem 1.5rem; border-radius: 0.75rem; border: 1px solid var(--border-color); border-left: 4px solid #3b82f6; background-color: var(--bg-card); margin-bottom: 1.5rem; box-shadow: 0 1px 2px 0 rgba(0, 0, 0, 0.05); }
    .shad-emitente-icon { background: rgba(59, 130, 246, 0.1); color: #3b82f6; height: 2.5rem; width: 2.5rem; display: flex; align-items: center; justify-content: center; border-radius: 0.5rem; font-size: 1.2rem; }
    
    /* Metric Cards Grid */
    .shad-metrics-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 1rem; margin-bottom: 2rem; }
    .shad-card { padding: 1.5rem; border-radius: 0.75rem; border: 1px solid var(--border-color); background-color: var(--bg-card); box-shadow: 0 1px 2px 0 rgba(0, 0, 0, 0.05); }
    .shad-card-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.5rem; }
    .shad-card-title { font-size: 0.875rem; font-weight: 500; color: var(--text-color); opacity: 0.8;}
    .shad-card-value { font-size: 1.5rem; font-weight: 700; }
    
    /* Componentes Gerais */
    hr { border-color: var(--border-color); margin: 2rem 0; }
    .stTabs [data-baseweb="tab-list"] { border-bottom: 1px solid var(--border-color); gap: 2rem; }
    .stTabs [data-baseweb="tab"] { background: transparent !important; border: none !important; padding-bottom: 1rem; font-weight: 500; }
    .stTabs [aria-selected="true"] { border-bottom: 2px solid var(--text-color) !important; color: var(--text-color) !important; }
</style>
""", unsafe_allow_html=True)


# --- 1. CABEÇALHO SUPERIOR FIXO ---
col_head1, col_head2 = st.columns([1, 1])
with col_head1:
    st.markdown("""
        <div class="shad-header-left">
            <div class="shad-icon-box">🧾</div>
            <div>
                <h1 class="shad-title">Central XML Fiscal</h1>
                <p class="shad-subtitle">Conversor SAT → NFC-e</p>
            </div>
        </div>
    """, unsafe_allow_html=True)
with col_head2:
    # Container vazio no topo para receber o botão de download após o processamento
    top_action_container = st.empty()


# --- 2. UPLOAD & EMPTY STATE ---
up = st.file_uploader("Arraste sua planilha SAT (.xlsx)", type="xlsx", label_visibility="collapsed")

if not up:
    st.markdown("""
        <div class="shad-hero">
            <div class="shad-badge">Processamento 100% local · seus dados não saem do navegador</div>
            <h2>Converta planilhas SAT em XMLs e dashboards fiscais</h2>
            <p style="color: var(--text-muted); max-width: 600px; margin: 0 auto;">
                Importe sua planilha de exportação SAT, visualize totais por CFOP e baixe um pacote ZIP com XMLs NFC-e (modelo 65) e relatório Excel pronto para auditoria.
            </p>
        </div>
    """, unsafe_allow_html=True)
else:
    with st.spinner("Processando base de dados..."):
        notas, emitente = extrair_dados_planilha(up.getvalue())
        
        # Cria a base plana (FlatItens)
        flat = []
        for ch, nt in notas.items():
            for it in nt['itens']:
                flat.append({
                    'Chave': ch, 'Nº Nota': nt['numero'], 'CFOP': it['cfop'], 'Produto': it['descricao'],
                    'VALOR BRUTO': it['valorTotal'], 'DESCONTOS': it['valorDesconto'], 
                    'VALOR LÍQUIDO': it['valorTotal'] + it.get('valorFrete',0) - it['valorDesconto'],
                    'BC ICMS': it['valorIcmsBc'], 'ICMS': it['valorIcms']
                })
        df = pd.DataFrame(flat)
        
        tot_b = df['VALOR BRUTO'].sum()
        tot_d = df['DESCONTOS'].sum()
        tot_l = df['VALOR LÍQUIDO'].sum()

        # --- 3. BARRA DE EMITENTE (Estilo Card) ---
        st.markdown(f"""
            <div class="shad-emitente-card">
                <div class="shad-emitente-icon">🏢</div>
                <div>
                    <div style="font-size: 0.7rem; font-weight: 600; text-transform: uppercase; color: var(--text-muted); margin-bottom: 2px;">Emitente</div>
                    <div style="font-weight: 600; font-size: 1rem;">{emitente["razao"]}</div>
                    <div style="font-size: 0.75rem; color: var(--text-muted);">CNPJ {emitente["cnpj"]} · IE {emitente["ie"] or "—"} · {emitente["xMun"]}/{emitente["uf"]}</div>
                </div>
            </div>
        """, unsafe_allow_html=True)

        # --- 4. CARDS DE MÉTRICAS ---
        st.markdown(f"""
            <div class="shad-metrics-grid">
                <div class="shad-card">
                    <div class="shad-card-header"><span class="shad-card-title">Quantidade de Notas</span> <span>📄</span></div>
                    <div class="shad-card-value">{len(notas)}</div>
                </div>
                <div class="shad-card">
                    <div class="shad-card-header"><span class="shad-card-title">Valor Bruto</span> <span style="color: #3b82f6;">💰</span></div>
                    <div class="shad-card-value">{format_moeda_br(tot_b)}</div>
                </div>
                <div class="shad-card">
                    <div class="shad-card-header"><span class="shad-card-title">Descontos</span> <span style="color: #f59e0b;">📉</span></div>
                    <div class="shad-card-value">{format_moeda_br(tot_d)}</div>
                </div>
                <div class="shad-card">
                    <div class="shad-card-header"><span class="shad-card-title">Valor Líquido</span> <span style="color: #10b981;">✅</span></div>
                    <div class="shad-card-value">{format_moeda_br(tot_l)}</div>
                </div>
            </div>
        """, unsafe_allow_html=True)

        # --- 5. TABS SHADCN ---
        tab_dash, tab_base = st.tabs(["📊 Dashboard Fiscal", "📋 Base Completa"])

        with tab_dash:
            resumo = df.groupby('CFOP').agg({'VALOR BRUTO':'sum', 'DESCONTOS':'sum', 'VALOR LÍQUIDO':'sum', 'BC ICMS':'sum', 'ICMS':'sum'}).reset_index()
            
            c1, c2 = st.columns([1.6, 1], gap="large")
            with c1:
                st.markdown('<div class="shad-card">', unsafe_allow_html=True)
                st.markdown("<h3 style='font-size:1rem; margin-bottom:1rem;'>Resumo por CFOP</h3>", unsafe_allow_html=True)
                df_v = resumo.copy()
                for c in ['VALOR BRUTO', 'DESCONTOS', 'VALOR LÍQUIDO', 'BC ICMS', 'ICMS']: 
                    df_v[c] = df_v[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
                st.dataframe(df_v, use_container_width=True, hide_index=True)
                st.markdown('</div>', unsafe_allow_html=True)
                
            with c2:
                st.markdown('<div class="shad-card">', unsafe_allow_html=True)
                st.markdown("<h3 style='font-size:1rem; margin-bottom:1rem;'>Representatividade CFOP</h3>", unsafe_allow_html=True)
                fig = px.pie(resumo, names='CFOP', values='VALOR LÍQUIDO', hole=0.5, color_discrete_sequence=px.colors.qualitative.Pastel)
                fig.update_layout(paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)', font_color='gray', margin=dict(t=0, b=0, l=0, r=0), height=300)
                st.plotly_chart(fig, use_container_width=True)
                st.markdown('</div>', unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            st.markdown('<div class="shad-card">', unsafe_allow_html=True)
            st.markdown("<h3 style='font-size:1rem; margin-bottom:1rem;'>🔎 Auditoria por CFOP</h3>", unsafe_allow_html=True)
            sel_cfop = st.selectbox("Selecione um CFOP para detalhar as notas:", ["Todos os CFOPs"] + list(resumo['CFOP'].unique()), label_visibility="collapsed")
            
            det = df if sel_cfop == "Todos os CFOPs" else df[df['CFOP'] == sel_cfop]
            det_v = det.copy()
            for c in ['VALOR BRUTO', 'DESCONTOS', 'VALOR LÍQUIDO', 'BC ICMS', 'ICMS']: 
                det_v[c] = det_v[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
            st.dataframe(det_v, use_container_width=True, hide_index=True)
            st.markdown('</div>', unsafe_allow_html=True)

        with tab_base:
            st.markdown('<div class="shad-card">', unsafe_allow_html=True)
            st.markdown(f"<h3 style='font-size:1rem; margin-bottom:1rem;'>Detalhamento Geral · {len(df)} itens</h3>", unsafe_allow_html=True)
            df_all = df.copy()
            for c in ['VALOR BRUTO', 'DESCONTOS', 'VALOR LÍQUIDO', 'BC ICMS', 'ICMS']: 
                df_all[c] = df_all[c].apply(lambda x: f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
            st.dataframe(df_all, use_container_width=True, hide_index=True)
            st.markdown('</div>', unsafe_allow_html=True)

        # --- 6. EXPORTAÇÃO EXCEL & ZIP ---
        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine='openpyxl') as writer:
            resumo.to_excel(writer, sheet_name='Resumo', index=False)
            df.to_excel(writer, sheet_name='Base_Completa', index=False)
            wb = writer.book
            hf, tf = PatternFill("solid", "F8FAFC"), PatternFill("solid", "F1F5F9")
            hfont, tfont = Font(color="0F172A", bold=True), Font(color="0F172A", bold=True)
            for sn in wb.sheetnames:
                ws = wb[sn]
                ws.sheet_view.showGridLines = False
                ws.insert_rows(1)
                ws['A1'] = "TOTAIS (SUBTOTAL DINÂMICO):"
                ws['A1'].font, ws['A1'].fill = tfont, tf
                for c in ws["2:2"]: c.fill, c.font = hf, hfont
                for col in ws.columns:
                    l = get_column_letter(col[0].column)
                    if any(f in str(ws[f"{l}2"].value).upper() for f in ['BRUTO', 'DESC', 'LIQ', 'BC', 'ICMS']):
                        ws[f"{l}1"] = f"=SUBTOTAL(9, {l}3:{l}{ws.max_row})"
                        ws[f"{l}1"].number_format = '"R$" #,##0.00'
                        ws[f"{l}1"].font, ws[f"{l}1"].fill = tfont, tf
                    ws.column_dimensions[l].width = 20
                ws.freeze_panes = "A3"
                ws.auto_filter.ref = f"A2:{get_column_letter(ws.max_column)}{ws.max_row}"

        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as z:
            for ch, nt in notas.items(): z.writestr(f"xmls/NFe_{nt['numero']}.xml", gerar_xml(ch, nt, emitente))
            z.writestr("Relatorio_Fiscal.xlsx", excel_buf.getvalue())
        
        # Injeta o botão de download no container vazio lá do Top Header
        with top_action_container:
            st.markdown('<div style="text-align: right; margin-top: 5px;">', unsafe_allow_html=True)
            st.download_button(
                "⬇️ Baixar XML + Excel", 
                zip_buf.getvalue(), 
                f"Fiscal_{datetime.now():%d%m%Y}.zip", 
                type="primary"
            )
            st.markdown('</div>', unsafe_allow_html=True)
