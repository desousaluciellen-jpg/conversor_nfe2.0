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
# 1. FUNÇÕES DE PROCESSAMENTO COM CACHE
# ==========================================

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
    
    notas = {}
    emitente = {}
    
    for r in range(2, ws.max_row+1):
        row = {h: ws.cell(r,c).value for c,h in enumerate(headers,1)}
        chave = row.get('ChaveAcesso')
        
        if chave and row.get('DescricaoProduto'):
            if not emitente:
                # Extração Dinâmica do Emitente baseada nos cabeçalhos da planilha
                emitente = {
                    'cnpj': str(row.get('CnpjEmitente') or ''),
                    'razao': str(row.get('RazaoSocialEmitente') or 'Não informado'),
                    'fantasia': str(row.get('NomeFantasiaEmitente') or row.get('RazaoSocialEmitente') or ''),
                    'ie': str(row.get('InscricaoEstadualEmitente') or ''),
                    'logradouro': str(row.get('LogradouroEmitente') or 'Rua não informada'),
                    'numero': str(row.get('NumeroEmitente') or 'S/N'),
                    'bairro': str(row.get('BairroEmitente') or 'Bairro não informado'),
                    'cMun': str(row.get('CodigoMunicipioEmitente') or '4209102'), # Joinville como fallback
                    'xMun': str(row.get('MunicipioEmitente') or 'Joinville'),
                    'uf': str(row.get('UfEmitente') or 'SC'),
                    'cep': str(row.get('CepEmitente') or ''),
                    'fone': str(row.get('TelefoneEmitente') or ''),
                    'crt': str(row.get('CrtEmitente') or '1') # 1=Simples Nacional
                }
            
            if chave not in notas:
                notas[chave] = {'serie':None,'numero':None,'dataEmissao':None,'cnpjEmitente':None,'itens':[]}
                
            notas[chave]['serie'] = row.get('SerieDocumento')
            notas[chave]['numero'] = row.get('NumeroDocumento')
            notas[chave]['dataEmissao'] = row.get('DataEmissaoNfe')
            notas[chave]['cnpjEmitente'] = row.get('CnpjEmitente')
            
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
    if isinstance(data, datetime): data_str = data.strftime('%Y-%m-%d')
    else: data_str = str(data)[:10]
    
    # cUF extraído dinamicamente (primeiros 2 dígitos do código do município)
    cUF = emit['cMun'][:2] if emit['cMun'] else '42'
    
    xml_str = f'''<?xml version="1.0" encoding="utf-8"?><nfeProc xmlns="http://www.portalfiscal.inf.br/nfe" versao="4.00"><NFe xmlns="http://www.portalfiscal.inf.br/nfe"><infNFe Id="NFe{chave}" versao="4.00"><ide><cUF>{cUF}</cUF><cNF>{str(nota['numero']).zfill(8)}</cNF><natOp>VENDA DE MERCADORIAS</natOp><mod>65</mod><serie>{nota['serie']}</serie><nNF>{nota['numero']}</nNF><dhEmi>{data_str}T20:10:12-03:00</dhEmi><tpNF>1</tpNF><idDest>1</idDest><cMunFG>{emit['cMun']}</cMunFG><tpImp>4</tpImp><tpEmis>1</tpEmis><cDV>6</cDV><tpAmb>1</tpAmb><finNFe>1</finNFe><indFinal>1</indFinal><indPres>1</indPres><procEmi>0</procEmi><verProc>1.00</verProc></ide><emit><CNPJ>{emit['cnpj']}</CNPJ><xNome>{emit['razao']}</xNome><xFant>{emit['fantasia']}</xFant><enderEmit><xLgr>{emit['logradouro']}</xLgr><nro>{emit['numero']}</nro><xBairro>{emit['bairro']}</xBairro><cMun>{emit['cMun']}</cMun><xMun>{emit['xMun']}</xMun><UF>{emit['uf']}</UF><CEP>{emit['cep']}</CEP><cPais>1058</cPais><xPais>BRASIL</xPais><fone>{emit['fone']}</fone></enderEmit><IE>{emit['ie']}</IE><CRT>{emit['crt']}</CRT></emit>'''
    
    total_prod=total_frete=total_seg=total_desc=total_outro=0
    for idx,item in enumerate(nota['itens'],1):
        total_prod+=item['valorTotal']
        total_frete+=item.get('valorFrete',0)
        total_seg+=item.get('valorSeguro',0)
        total_desc+=item.get('valorDesconto',0)
        total_outro+=item.get('valorOutras',0)
        
        icms_tag=item.get('icmsTag','ICMSSN500')
        if icms_tag=='ICMSSN102':
            icms_xml='''<ICMS><ICMSSN102><orig>0</orig><CSOSN>102</CSOSN></ICMSSN102></ICMS>'''
            pis_xml='''<PIS><PISOutr><CST>49</CST><qBCProd>0.0000</qBCProd><vAliqProd>0.0000</vAliqProd><vPIS>0.00</vPIS></PISOutr></PIS>'''
            cofins_xml='''<COFINS><COFINSOutr><CST>49</CST><vBC>0.00</vBC><pCOFINS>0.00</pCOFINS><vCOFINS>0.00</vCOFINS></COFINSOutr></COFINS>'''
        else:
            icms_xml='''<ICMS><ICMSSN500><orig>0</orig><CSOSN>500</CSOSN><vBCSTRet>0.00</vBCSTRet><pST>0.00</pST><vICMSSTRet>0.00</vICMSSTRet></ICMSSN500></ICMS>'''
            pis_xml='''<PIS><PISNT><CST>04</CST></PISNT></PIS>'''
            cofins_xml='''<COFINS><COFINSNT><CST>04</CST></COFINSNT></COFINS>'''
            
        prod_xml=f'''<prod><cProd>{item['codigo']}</cProd><cEAN>SEM GTIN</cEAN><xProd>{item['descricao']}</xProd><NCM>{item['ncm']}</NCM><CFOP>{item['cfop']}</CFOP><uCom>UN</uCom><qCom>{item['quantidade']:.2f}</qCom><vUnCom>{item['valorUnitario']:.2f}</vUnCom><vProd>{item['valorTotal']:.2f}</vProd><cEANTrib>SEM GTIN</cEANTrib><uTrib>UN</uTrib><qTrib>{item['quantidade']:.2f}</qTrib><vUnTrib>{item['valorUnitario']:.2f}</vUnTrib>'''
        if item.get('valorFrete',0)>0: prod_xml+=f'''<vFrete>{item['valorFrete']:.2f}</vFrete>'''
        if item.get('valorSeguro',0)>0: prod_xml+=f'''<vSeg>{item['valorSeguro']:.2f}</vSeg>'''
        if item.get('valorDesconto',0)>0: prod_xml+=f'''<vDesc>{item['valorDesconto']:.2f}</vDesc>'''
        if item.get('valorOutras',0)>0: prod_xml+=f'''<vOutro>{item['valorOutras']:.2f}</vOutro>'''
        prod_xml+='''<indTot>1</indTot></prod>'''
        xml_str+=f'''<det nItem="{idx}">{prod_xml}<imposto>{icms_xml}{pis_xml}{cofins_xml}</imposto></det>'''
        
    vNF=total_prod+total_frete+total_seg+total_outro-total_desc
    xml_str+=f'''<total><ICMSTot><vBC>0.00</vBC><vICMS>0.00</vICMS><vICMSDeson>0.00</vICMSDeson><vFCP>0.00</vFCP><vBCST>0.00</vBCST><vST>0.00</vST><vFCPST>0.00</vFCPST><vFCPSTRet>0.00</vFCPSTRet><vProd>{total_prod:.2f}</vProd><vFrete>{total_frete:.2f}</vFrete><vSeg>{total_seg:.2f}</vSeg><vDesc>{total_desc:.2f}</vDesc><vII>0.00</vII><vIPI>0.00</vIPI><vIPIDevol>0.00</vIPIDevol><vPIS>0.00</vPIS><vCOFINS>0.00</vCOFINS><vOutro>{total_outro:.2f}</vOutro><vNF>{vNF:.2f}</vNF></ICMSTot></total><transp><modFrete>9</modFrete></transp><pag><detPag><tPag>04</tPag><vPag>{vNF:.2f}</vPag><card><tpIntegra>2</tpIntegra></card></detPag></pag></infNFe></NFe></nfeProc>'''
    return xml_str

# ==========================================
# 2. INTERFACE DE USUÁRIO (STREAMLIT)
# ==========================================

st.set_page_config(page_title="Central XML Fiscal", page_icon="📄", layout="wide")

try:
    with open("xml_icon.png","rb") as f: 
        icon = f'<img src="data:image/png;base64,{base64.b64encode(f.read()).decode()}" width="68" style="flex-shrink:0">'
except: 
    icon = "📄"

st.markdown("""
<style>
.hero { background: linear-gradient(135deg, #1e3a8a, #3b82f6); padding: 1.6rem 2rem; border-radius: 16px; color: white; display: flex; align-items: center; gap: 1rem; margin-bottom: 1.5rem; }
.metric-card { background: white; padding: 1rem; border-radius: 12px; border: 1px solid #e5e7eb; text-align: center; }
.metric-value { font-size: 1.6rem; font-weight: 700; color: #1e3a8a; }
</style>
""", unsafe_allow_html=True)

st.markdown(f'<div class="hero">{icon}<div><h1 style="margin:0">Central XML Fiscal</h1><p style="margin:0;opacity:.9">Importe sua planilha de itens SAT e converta seus dados do Excel em arquivos XML prontos para o seu sistema contábil.</p></div></div>', unsafe_allow_html=True)

up = st.file_uploader("Selecione a Planilha (.xlsx)", type="xlsx")

if up:
    with st.spinner("Lendo e estruturando dados fiscais..."):
        try:
            notas, emitente = extrair_dados_planilha(up.getvalue())
            
            itens = [i for n in notas.values() for i in n['itens']]
            df = pd.DataFrame(itens)
            
            total_bruto = df['valorTotal'].sum()
            total_desc = df['valorDesconto'].sum()
            total_liq = total_bruto - total_desc
            
            datas = pd.to_datetime([n['dataEmissao'] for n in notas.values()], errors='coerce').dropna()
            periodo = f"{datas.min():%d/%m/%Y} a {datas.max():%d/%m/%Y}" if not datas.empty else "-"
            
            resumo = df.groupby('cfop').agg(Qtde_Itens=('valorTotal','count'),Valor_Bruto=('valorTotal','sum'),Descontos=('valorDesconto','sum')).reset_index()
            resumo['Valor_Liquido'] = resumo['Valor_Bruto'] - resumo['Descontos']

            st.info(f"**Emitente:** {emitente['razao']} • **CNPJ:** {emitente['cnpj']} • **Período:** {periodo}", icon="🏢")
            
            c1, c2, c3, c4 = st.columns(4)
            for col, lab, val in zip([c1,c2,c3,c4], ["Notas", "Bruto", "Descontos", "Líquido"], [len(notas), total_bruto, total_desc, total_liq]):
                formatted_val = "R$ {:,.2f}".format(val).replace(',', 'X').replace('.', ',').replace('X', '.') if lab != "Notas" else val
                col.markdown(f'<div class="metric-card"><div>{lab}</div><div class="metric-value">{formatted_val}</div></div>', unsafe_allow_html=True)

            st.write("---")

            aba_dash, aba_dados = st.tabs(["📊 Dashboard Fiscal", "📋 Base Completa Extraída"])
            
            with aba_dash:
                a, b = st.columns([1.2, 1])
                with a: 
                    st.subheader("Resumo por CFOP")
                    st.dataframe(resumo, use_container_width=True, hide_index=True)
                with b: 
                    st.subheader("Representatividade CFOP")
                    st.plotly_chart(px.pie(resumo, names='cfop', values='Valor_Liquido', hole=0.4), use_container_width=True)

            with aba_dados:
                st.subheader("Detalhamento dos Itens")
                completo = []
                for chave, nota in notas.items():
                    for it in nota['itens']:
                        completo.append({
                            'Chave':chave,'Nº':nota['numero'],'CFOP':it['cfop'],'Produto':it['descricao'],
                            'Bruto':it['valorTotal'],'Desc':it['valorDesconto'],'Frete':it['valorFrete'],
                            'Seg':it['valorSeguro'],'Outras':it['valorOutras'],
                            'Liquido':it['valorTotal']+it['valorFrete']+it['valorSeguro']+it['valorOutras']-it['valorDesconto'],
                            'BC ICMS':it['valorIcmsBc'],'ICMS':it['valorIcms'],'CST':it['icmsTributacao']
                        })
                df_comp = pd.DataFrame(completo)
                st.dataframe(df_comp, use_container_width=True, hide_index=True)

            # ==========================================
            # 3. MOTOR DE EXPORTAÇÃO (TOTALIZADOR DINÂMICO E FORMATADO)
            # ==========================================
            st.write("---")
            st.subheader("📦 Exportação")
            
            excel_buffer = io.BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                resumo.to_excel(writer, sheet_name='Por CFOP', index=False)
                df_comp.to_excel(writer, sheet_name='Completo', index=False)
                
                workbook = writer.book
                header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
                total_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
                header_font = Font(color="FFFFFF", bold=True)
                total_font = Font(color="1E3A8A", bold=True)
                align_center = Alignment(horizontal="center", vertical="center")
                
                for sheet_name in workbook.sheetnames:
                    worksheet = workbook[sheet_name]
                    worksheet.sheet_view.showGridLines = False
                    worksheet.insert_rows(1)
                    worksheet['A1'] = "TOTAIS FILTRADOS:"
                    worksheet['A1'].font = total_font
                    worksheet['A1'].fill = total_fill
                    
                    max_row = worksheet.max_row
                    for cell in worksheet["2:2"]:
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = align_center
                    
                    for col in worksheet.columns:
                        col_letter = get_column_letter(col[0].column)
                        header_name = str(worksheet[f"{col_letter}2"].value)
                        finance_cols = ['Bruto', 'Desc', 'Liquido', 'ICMS', 'Frete', 'Seg', 'Outras', 'Valor']
                        
                        if any(f in header_name for f in finance_cols):
                            worksheet[f"{col_letter}1"] = f"=SUBTOTAL(9, {col_letter}3:{col_letter}{max_row})"
                            worksheet[f"{col_letter}1"].number_format = '"R$" #,##0.00'
                            worksheet[f"{col_letter}1"].font = total_font
                            worksheet[f"{col_letter}1"].fill = total_fill
                        
                        max_length = 0
                        for cell in col:
                            try:
                                if len(str(cell.value)) > max_length: max_length = len(str(cell.value))
                            except: pass
                            if cell.row > 2 and any(f in header_name for f in finance_cols):
                                cell.number_format = '"R$" #,##0.00'
                        worksheet.column_dimensions[col_letter].width = max_length + 3
                    
                    worksheet.freeze_panes = "A3"
                    worksheet.auto_filter.ref = f"A2:{get_column_letter(worksheet.max_column)}{max_row}"

            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as z:
                for chave, nota in notas.items():
                    # PASSANDO O EMITENTE DINÂMICO PARA O GERADOR DE XML
                    z.writestr(f"xmls/NFe_{nota['numero']}.xml", gerar_xml(chave, nota, emitente))
                z.writestr("Relatorio_Fiscal_Dinamico.xlsx", excel_buffer.getvalue())
            
            st.download_button(
                label="⬇️ BAIXAR PACOTE COMPLETO", 
                data=zip_buf.getvalue(), 
                file_name=f"Pacote_Fiscal_{datetime.now():%Y%m%d}.zip",
                type="primary",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"Erro ao processar planilha: {e}")
