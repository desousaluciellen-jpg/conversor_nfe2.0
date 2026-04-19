<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <title>Central XML Fiscal (Versão Refatorada)</title>
    <style>
        /* Estilos base simulando o tema claro padrão do Streamlit */
        body { font-family: "Source Sans Pro", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background-color: #FFFFFF; margin: 0; padding: 3rem 5rem; color: #31333F; }
        
        /* CSS Customizado (Hero e Métricas) */
        .hero { background: linear-gradient(135deg, #1e3a8a, #3b82f6); padding: 1.6rem 2rem; border-radius: 16px; color: white; display: flex; align-items: center; gap: 1rem; margin-bottom: 1.5rem; }
        .metric-card { background: white; padding: 1rem; border-radius: 12px; border: 1px solid #e5e7eb; text-align: center; flex: 1; box-shadow: 0 1px 2px rgba(0,0,0,0.05); }
        .metric-value { font-size: 1.6rem; font-weight: 700; color: #1e3a8a; margin-top: 0.5rem; }
        
        /* Layout simulado do Streamlit */
        .st-info { background-color: #e8f0fe; color: #1e4620; padding: 1rem; border-radius: 0.5rem; margin-bottom: 1.5rem; display: flex; gap: 0.5rem; align-items: center; border: 1px solid #b6d4fe; }
        .columns-4 { display: flex; gap: 1rem; margin-bottom: 2rem; }
        .columns-2 { display: flex; gap: 2rem; }
        .col-left { flex: 1.2; }
        .col-right { flex: 1; }
        
        /* Simulação do Uploader Carregado */
        .uploader-loaded { border: 1px solid #e6e6e6; border-radius: 0.5rem; padding: 1rem; margin-bottom: 1.5rem; background: #f8f9fa; display: flex; align-items: center; gap: 1rem; font-size: 14px; }
        
        /* Elementos de Tabela e Gráfico */
        table { width: 100%; border-collapse: collapse; font-size: 14px; border: 1px solid #f0f0f0; }
        th, td { padding: 10px; text-align: left; border-bottom: 1px solid #f0f0f0; }
        th { background-color: #f9f9f9; font-weight: 600; color: #555; }
        .chart-placeholder { background: #fafafa; border: 1px solid #eee; border-radius: 8px; height: 300px; display: flex; align-items: center; justify-content: center; color: #aaa; font-style: italic; }
        
        /* --- NOVIDADES DESTA VERSÃO --- */
        
        /* Simulação das Abas (st.tabs) */
        .tabs-container { border-bottom: 1px solid #ddd; margin-bottom: 1.5rem; display: flex; gap: 1.5rem; }
        .tab { padding: 0.7rem 0.5rem; color: #737373; font-size: 1.1rem; cursor: pointer; position: relative; }
        .tab.active { color: #31333F; font-weight: 600; }
        .tab.active::after { content: ''; position: absolute; bottom: -1px; left: 0; right: 0; height: 3px; background-color: #FF4B4B; border-radius: 3px 3px 0 0; }
        
        /* Divisória e Botão Primário (Download) */
        hr { border: 0; border-top: 1px solid #e6e6e6; margin: 2.5rem 0; }
        .st-button-primary { background-color: #FF4B4B; color: white; padding: 0.8rem 1.5rem; border: none; border-radius: 0.5rem; font-size: 1.1rem; cursor: pointer; width: 100%; text-align: center; display: block; font-weight: 500; transition: background-color 0.2s; box-shadow: 0 2px 4px rgba(255, 75, 75, 0.2); }
        .st-button-primary:hover { background-color: #ff3333; }
    </style>
</head>
<body>

    <div class="hero">
        <span style="font-size: 2.5rem;">📄</span>
        <div>
            <h1 style="margin:0; font-size: 2rem;">Central XML Fiscal</h1>
            <p style="margin:0;opacity:.9; font-size: 1.1rem;">Importe sua planilha de itens SAT e converta seus dados do Excel em arquivos XML prontos para o seu sistema contábil.</p>
        </div>
    </div>

    <div class="uploader-loaded">
        <span style="font-size: 20px;">📄</span>
        <div style="flex-grow: 1;">
            <strong>Planilha_Vendas_Abril.xlsx</strong><br>
            <small style="color: #666;">1.2 MB</small>
        </div>
        <button style="border:none; background:none; color: #FF4B4B; cursor:pointer; font-weight: bold;">✕ Remover file</button>
    </div>

    <div class="st-info">
        🏢 <span><strong>Emitente:</strong> DNA RESTAURANTE LTDA • <strong>CNPJ:</strong> 00.000.000/0001-00 • <strong>Período:</strong> 01/04/2026 a 18/04/2026</span>
    </div>

    <div class="columns-4">
        <div class="metric-card"><div style="color: #555;">Notas</div><div class="metric-value">142</div></div>
        <div class="metric-card"><div style="color: #555;">Bruto</div><div class="metric-value">R$ 52.400,00</div></div>
        <div class="metric-card"><div style="color: #555;">Descontos</div><div class="metric-value">R$ 1.150,00</div></div>
        <div class="metric-card"><div style="color: #555;">Líquido</div><div class="metric-value">R$ 51.250,00</div></div>
    </div>

    <hr style="margin: 1.5rem 0;">

    <div class="tabs-container">
        <div class="tab active">📊 Dashboard Fiscal</div>
        <div class="tab">📋 Base Completa Extraída</div>
    </div>

    <div class="columns-2">
        <div class="col-left">
            <h3 style="margin-top: 0; font-weight: 600; color: #31333F; font-size: 1.2rem;">Resumo por CFOP</h3>
            <table>
                <tr><th>cfop</th><th>Qtde_Itens</th><th>Valor_Bruto</th><th>Descontos</th><th>Valor_Liquido</th></tr>
                <tr><td>5102</td><td>85</td><td>30000.00</td><td>650.00</td><td>29350.00</td></tr>
                <tr><td>5405</td><td>57</td><td>22400.00</td><td>500.00</td><td>21900.00</td></tr>
            </table>
        </div>
        <div class="col-right">
            <h3 style="margin-top: 0; font-weight: 600; color: #31333F; font-size: 1.2rem;">Representatividade CFOP</h3>
            <div class="chart-placeholder">
                [ Gráfico de Pizza Plotly Renderizado Aqui ]
            </div>
        </div>
    </div>

    <hr>

    <h3 style="margin-top: 0; font-weight: 600; color: #31333F; font-size: 1.4rem;">📦 Exportação</h3>
    <p style="color: #555; margin-bottom: 1.5rem;">Seus arquivos XML e o relatório em Excel estão prontos para download.</p>
    
    <div class="st-button-primary">
        ⬇️ BAIXAR PACOTE COMPLETO (XMLs + Excel)
    </div>

</body>
</html>
