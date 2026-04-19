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
        
        # Identificação do Destinatário (Prioridade CNPJ, depois CPF)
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

# --- GERADORES DE XML (55 e 65) ---

def gerar_xml_universal(chave, nota, emit, modelo="65"):
    data_str = nota['dataEmissao'].strftime('%Y-%m-%d') if isinstance(nota['dataEmissao'], datetime) else str(nota['dataEmissao'])[:10]
    doc_tag = "CNPJ" if len(nota['destinatario']['doc']) > 11 else "CPF"
    dest_xml = f"<{doc_tag}>{nota['destinatario']['doc']}</{doc_tag}><xNome>{nota['destinatario']['nome']}</xNome>" if nota['destinatario']['doc'] else "<CPF/>"
    
    xml = f'''<?xml version="1.0" encoding="utf-8"?><nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe><infNFe Id="NFe{chave}" versao="4.00"><ide><cUF>42</cUF><mod>{modelo}</mod><serie>{nota['serie']}</serie><nNF>{nota['numero']}</nNF><dhEmi>{data_str}T10:00:00-03:00</dhEmi><tpNF>1</tpNF><cMunFG>{emit['cMun']}</cMunFG><tpAmb>1</tpAmb><finNFe>1</finNFe></ide><emit><CNPJ>{emit['cnpj']}</CNPJ><xNome>{emit['razao']}</xNome><enderEmit><xLgr>{emit.get('logradouro','Rua')}</xLgr><nro>{emit.get('numero','S/N')}</nro><cMun>{emit['cMun']}</cMun><xMun>{emit['xMun']}</xMun><UF>{emit['uf']}</UF></enderEmit><IE>{emit['ie']}</IE><CRT>{emit['crt']}</CRT></emit><dest>{dest_xml}</dest>'''
    
    v_prod = v_desc = 0
    for idx, i in enumerate(nota['itens'], 1):
        v_prod += i['valorTotal']; v_desc += i['valorDesconto']
        xml += f'''<det nItem="{idx}"><prod><cProd>{i['codigo']}</cProd><xProd>{i['descricao']}</xProd><NCM>{i['ncm']}</NCM><CFOP>{i['cfop']}</CFOP><uCom>UN</uCom><qCom>{i['quantidade']:.2f}</qCom><vUnCom>{i['valorUnitario']:.2f}</vUnCom><vProd>{i['valorTotal']:.2f}</vProd><vDesc>{i['valorDesconto']:.2f}</vDesc><indTot>1</indTot></prod><imposto><ICMS><ICMSSN102><orig>0</orig><CSOSN>102</CSOSN></ICMSSN102></ICMS></imposto></det>'''
    
    xml += f'''<total><ICMSTot><vProd>{v_prod:.2f}</vProd><vDesc>{v_desc:.2f}</vDesc><vNF>{(v_prod-v_desc):.2f}</vNF></ICMSTot></total><transp><modFrete>9</modFrete></transp></infNFe></NFe></nfeProc>'''
    return xml

# --- VISUALIZADORES HTML ---

def render_danfe_a4(chave, nota, emit):
    v_bruto = sum(i['valorTotal'] for i in nota['itens'])
    v_liq = v_bruto - sum(i['valorDesconto'] for i in nota['itens'])
    itens_html = "".join([f"<tr><td>{i['codigo']}</td><td>{i['descricao']}</td><td style='text-align:right'>{i['quantidade']:.2f}</td><td style='text-align:right'>{format_moeda_br(i['valorTotal'])}</td></tr>" for i in nota['itens']])
    
    return f'''
    <div style="background:#fff; color:#000; font-family:Arial; padding:10px; border:1px solid #000; width:700px; margin:auto; font-size:10px;">
        <div style="border:1px solid #000; padding:5px; margin-bottom:5px; display:flex; justify-content:space-between;">
            <div><strong>{emit['razao']}</strong><br>{emit['cnpj']}<br>{emit['uf']}</div>
            <div style="text-align:center; border-left:1px solid #000; padding-left:20px;"><strong>DANFE</strong><br>NF-e A4<br>Nº {nota['numero']}</div>
            <div style="border-left:1px solid #000; padding-left:20px;">CHAVE DE ACESSO:<br>{chave}</div>
        </div>
        <div style="border:1px solid #000; padding:5px; margin-bottom:5px;"><strong>DESTINATÁRIO:</strong> {nota['destinatario']['nome']} | DOC: {nota['destinatario']['doc']}</div>
        <div style="border:1px solid #000; padding:5px; margin-bottom:5px;"><strong>CÁLCULO DO IMPOSTO:</strong> Base: {format_moeda_br(v_bruto)} | Total NF: {format_moeda_br(v_liq)}</div>
        <table style="width:100%; border:1px solid #000; border-collapse:collapse;">
            <tr style="background:#eee;"><th>Cód</th><th>Descrição</th><th>Qtd</th><th>Total</th></tr>
            {itens_html}
        </table>
        <div style="text-align:center; margin-top:20px;" class="no-print"><button onclick="window.print()" style="padding:10px; cursor:pointer;">🖨️ Imprimir A4 / PDF</button></div>
    </div>
    <style>@media print {{ .no-print {{display:none;}} }}</style>
    '''

# ==========================================
# 2. INTERFACE STREAMLIT
# ==========================================

st.set_page_config(page_title="Central XML Fiscal", layout="wide")

with st.sidebar:
    st.title("⚙️ Configurações")
    modelo_selecionado = st.selectbox("Modelo de Emissão:", ["Modelo 65 (NFC-e Cupom)", "Modelo 55 (NF-e A4)"])
    up = st.file_uploader("Importar Planilha SAT", type="xlsx")
    st.divider()
    container_download = st.empty()

if up:
    notas, emitente = extrair_dados_planilha(up.getvalue())
    df_full = pd.DataFrame([{'Nº': n['numero'], 'Destinatário': n['destinatario']['nome'], 'Líquido': sum(i['valorTotal']-i['valorDesconto'] for i in n['itens'])} for n in notas.values()])
    
    st.title("📄 Central XML Fiscal")
    st.info(f"Emitente Identificado: {emitente['razao']} | CNPJ: {emitente['cnpj']}")
    
    t1, t2, t3 = st.tabs(["📊 Dashboard", "📋 Dados", "🖨️ Visualizador"])
    
    with t3:
        sel = st.selectbox("Selecionar Nota:", list(notas.keys()))
        mod_cod = "55" if "55" in modelo_selecionado else "65"
        if mod_cod == "55":
            components.html(render_danfe_a4(sel, notas[sel], emitente), height=800, scrolling=True)
        else:
            # Reutiliza o renderizador de cupom anterior (simplificado aqui para o exemplo)
            st.write("Visualização de Cupom em desenvolvimento para este lote.")

    # Exportação lógica
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, 'w') as z:
        for ch, nt in notas.items():
            z.writestr(f"NFe_{nt['numero']}.xml", gerar_xml_universal(ch, nt, emitente, mod_cod))
    
    container_download.download_button("⬇️ BAIXAR PACOTE XML", zip_buf.getvalue(), "Lote_Fiscal.zip", type="primary")
