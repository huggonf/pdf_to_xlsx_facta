import streamlit as st
import pandas as pd
import fitz  # PyMuPDF
import io
import time

# --- 1. CONFIGURAÇÃO DA PÁGINA ---
st.set_page_config(page_title="PDF to Excel - Facta", layout="wide")

# --- 2. ESTILO CSS E TRADUTOR ---
st.markdown("""
    <style>
    /* Container para centralizar o botão */
    div.stDownloadButton {
        display: flex;
        justify-content: center;
        margin-top: 20px;
    }
    
    /* Estilização do botão com tamanho controlado */
    div.stDownloadButton > button:first-child {
        background-color: #28a745;
        color: white;
        height: 3.5em;
        width: 350px !important; /* Tamanho fixo e menor */
        font-size: 20px; /* Mantive o tamanho da fonte que você gostou */
        font-weight: bold;
        border-radius: 10px;
        border: 2px solid #1e7e34;
        box-shadow: 0px 4px 10px rgba(0, 0, 0, 0.15);
        transition: 0.3s;
    }
    
    div.stDownloadButton > button:first-child:hover {
        background-color: #218838;
        transform: scale(1.03);
        border-color: #1e7e34;
    }
    </style>
    <meta name="google" content="notranslate">
""", unsafe_allow_html=True)

# --- FUNÇÕES ---

def converter_para_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Dados')
    return output.getvalue()

# --- INTERFACE ---

st.title("Converter PDF para Excel Facta")
st.info("Transforma o PDF da esteira em EXCEL")

uploaded_file = st.file_uploader("Anexe o PDF", type="pdf")

if uploaded_file:
    file_id = f"{uploaded_file.name}_{uploaded_file.size}"
    
    if "current_file" not in st.session_state or st.session_state.current_file != file_id:
        st.session_state.df_pronto = None
        st.session_state.current_file = file_id

    if st.session_state.df_pronto is None:
        all_data = []
        colunas = None
        
        file_bytes = uploaded_file.read()
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        total_paginas = len(doc)
        
        txt_progresso = st.empty()
        bar_progresso = st.progress(0)
        
        start_time = time.time()

        for i, pagina in enumerate(doc):
            tabs = pagina.find_tables()
            
            # --- O PULO DO GATO: SÓ PROCESSA SE TIVER TABELA ---
            if tabs and len(tabs.tables) > 0:
                tabela_extraida = tabs[0].extract()
                
                if colunas is None:
                    # Define as colunas a partir da primeira tabela encontrada
                    colunas = tabela_extraida[0]
                    all_data.extend(tabela_extraida[1:])
                else:
                    all_data.extend(tabela_extraida)
            
            # Atualização visual (a cada 5 páginas para manter velocidade)
            if i % 1 == 0 or i == total_paginas - 1:
                prog = (i + 1) / total_paginas
                txt_progresso.markdown(f"**Analisando dados:** {int(prog*100)}% | Página {i+1}/{total_paginas} | {len(all_data)} linhas")
                bar_progresso.progress(prog)
        
        end_time = time.time()
        
        if len(all_data) > 0:
            all_data.pop() # Remove a última linha (Rodapé)
        
        # Criar DataFrame apenas se houver dados
        if all_data and colunas:
            df = pd.DataFrame(all_data, columns=colunas)
            
            # Tratamento da coluna Valor (o que já tínhamos)
            if 'Valor' in df.columns:
                df['Valor'] = (df['Valor'].astype(str)
                               .str.replace('.', '', regex=False)
                               .str.replace(',', '.', regex=False)
                               .str.strip())
                df['Valor'] = pd.to_numeric(df['Valor'], errors='coerce')
            
            # NOVO: Tratamento da coluna Data Cadastro
            if 'Data Cadastro' in df.columns:
                df['Data Cadastro'] = pd.to_datetime(df['Data Cadastro'], format='%m/%d/%Y', errors='coerce').dt.strftime('%d/%m/%Y')

            # Garante que o restante seja texto
            for col in df.columns:
                if col not in ['Valor', 'Data Cadastro']:
                    df[col] = df[col].astype(str).replace('None', '')
                    
            st.session_state.df_pronto = df
            st.session_state.tempo_gasto = end_time - start_time
            st.session_state.excel_bytes = converter_para_excel(df)
        
        txt_progresso.empty()
        bar_progresso.empty()

    # Exibição Final
    if st.session_state.get('df_pronto') is not None:
        st.success(f"Sucesso! {len(st.session_state.df_pronto)} linhas encontradas.")
        #st.success(f"⚡ Processado em {st.session_state.tempo_gasto:.2f} segundos!")
        
        nome_excel = f"{uploaded_file.name.rsplit('.', 1)[0]}.xlsx"
        st.download_button(
            label="📥 BAIXAR PLANILHA",
            data=st.session_state.excel_bytes,
            file_name=nome_excel,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.subheader("Prévia dos Dados")
        st.dataframe(st.session_state.df_pronto.head(5), use_container_width=True)
    else:
        if uploaded_file:
            st.warning("Nenhuma tabela válida foi encontrada no PDF.")


st.markdown("by Hugo Fonseca")
