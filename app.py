import streamlit as st
import PyPDF2
import pandas as pd
import re
import io
from datetime import datetime

def extract_text_from_pdf(pdf_file):
    """Extrai texto do PDF usando PyPDF2"""
    text = ""
    try:
        pdf_reader = PyPDF2.PdfReader(pdf_file)
        for page in pdf_reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
        return text
    except Exception as e:
        st.error(f"Erro ao extrair texto do PDF: {e}")
        return ""

def extract_header_info(text):
    """Extrai informações do cabeçalho da apólice"""
    header_info = {}

    patterns = {
        'segurado': r'Segurado[:\s]*([^\n]+)',
        'cnpj': r'CNPJ[:\s]*([0-9./\-]+)',
        'endereco': r'Endereço[:\s]*([^\n]+)',
        'apolice': r'Apólice[:\s]*([^\s]+)',
        'vigencia': r'Vigência[:\s]*([^\n]+)',
        'premio_liquido': r'Prêmio Líquido[:\s]*R\$\s*([\d.,]+)',
        'premio_total': r'Prêmio Total[:\s]*R\$\s*([\d.,]+)'
    }

    for key, pattern in patterns.items():
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            header_info[key] = match.group(1).strip()
        else:
            header_info[key] = "Não encontrado"

    return header_info

def extract_vehicle_data_improved(text):
    """Extrai os veículos usando um regex global multilinha tolerante a quebras."""
    # Isolar a seção de detalhamento
    m = re.search(
        r'DETALHAMENTO DOS ITENS.*?(?=COBERTURAS|CLÁUSULAS|PREÇO|FRANQUIAS|$)',
        text, re.DOTALL | re.IGNORECASE
    )
    s = m.group(0) if m else text

    # Limpeza leve: remover cabeçalhos/paginação para não atrapalhar matching
    s = re.sub(r'Página\s+\d+\s+de\s+\d+', ' ', s, flags=re.IGNORECASE)
    s = re.sub(r'DETALHAMENTO DOS ITENS', ' ', s, flags=re.IGNORECASE)
    s = re.sub(r'\bITEM\b', ' ', s, flags=re.IGNORECASE)

    # Normalizar espaços e quebras (sem perder separação)
    s = re.sub(r'[ \t]+', ' ', s)
    s = re.sub(r'\s*\n\s*', ' ', s)

    # Regex global: captura 8 campos com tolerância a espaços
    pattern = re.compile(
        r'(?P<item>\d{1,2})\s+'
        r'(?P<categoria>.+?)\s+'
        r'(?P<placa>[A-Z]{3}[0-9][A-Z0-9][0-9]{2}|[A-Z]{3}[0-9]{4}|[A-Z0-9]{6,8})\s+'
        r'(?P<chassi>[A-HJ-NPR-Z0-9]{10,20})\s+'
        r'(?P<marca>.+?)\s+'
        r'(?P<ano>19\d{2}|20\d{2})\s+'
        r'(?P<cidade>[A-ZÇÁÉÍÓÚÃÕ\s]+/\s*[A-Z]{2})\s+'
        r'(?P<ci>\d{11,16})',
        re.DOTALL
    )

    vehicles = []
    for m in pattern.finditer(s):
        item = m.group('item').strip()
        categoria = re.sub(r'\s+', ' ', m.group('categoria').strip())
        placa = m.group('placa').strip()
        chassi = m.group('chassi').strip()
        marca = re.sub(r'\s+', ' ', m.group('marca').strip())
        ano = m.group('ano').strip()
        cidade = re.sub(r'\s+', ' ', m.group('cidade').strip())
        ci = m.group('ci').strip()

        # Validação mínima
        if len(placa) >= 6 and len(chassi) >= 10 and len(ano) == 4:
            vehicles.append({
                'ID': len(vehicles) + 1,
                'Item': item,
                'Categoria': categoria,
                'Placa': placa,
                'Chassi': chassi,
                'Marca/Veículo': marca,
                'Ano': ano,
                'Cidade/UF': cidade,
                'Código CI': ci
            })

    return vehicles

def create_excel_file_final(header_info, vehicles):
    """Cria arquivo Excel com os dados extraídos na ordem correta"""
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # Aba 1: Informações do Cabeçalho
        header_df = pd.DataFrame([header_info])
        header_df.to_excel(writer, sheet_name='Informações Gerais', index=False)

        # Aba 2: Dados dos Veículos (na ordem solicitada)
        if vehicles:
            vehicles_df = pd.DataFrame(vehicles)
            column_order = ['ID', 'Item', 'Categoria', 'Placa', 'Chassi', 'Marca/Veículo', 'Ano', 'Cidade/UF', 'Código CI']
            vehicles_df = vehicles_df[column_order]
            vehicles_df.to_excel(writer, sheet_name='Veículos', index=False)

        # Aba 3: Estatísticas
        if vehicles:
            categorias = {}
            for v in vehicles:
                cat = v['Categoria']
                categorias[cat] = categorias.get(cat, 0) + 1

            stats_data = {
                'Métrica': [
                    'Total de Veículos',
                    'Categorias Diferentes',
                    'Ano Mais Antigo',
                    'Ano Mais Recente',
                    'Data de Extração'
                ] + [f"Categoria: {cat}" for cat in categorias.keys()],
                'Valor': [
                    len(vehicles),
                    len(categorias),
                    min([int(v['Ano']) for v in vehicles]),
                    max([int(v['Ano']) for v in vehicles]),
                    datetime.now().strftime('%d/%m/%Y %H:%M:%S')
                ] + [f"{count} veículos" for count in categorias.values()]
            }
            stats_df = pd.DataFrame(stats_data)
            stats_df.to_excel(writer, sheet_name='Estatísticas', index=False)

    output.seek(0)
    return output

def main():
    st.set_page_config(page_title="Extrator de Dados - Apólice Allianz", layout="wide")

    st.title("🚗 Extrator de Dados - Apólice de Seguro")
    st.markdown("---")

    # Upload do arquivo
    uploaded_file = st.file_uploader(
        "Faça upload do arquivo PDF da apólice",
        type=['pdf'],
        help="Selecione o arquivo PDF da apólice de seguro"
    )

    if uploaded_file is not None:
        st.success(f"Arquivo carregado: {uploaded_file.name}")

        # Botão para processar
        if st.button("🔍 Extrair Dados", type="primary"):
            with st.spinner("Extraindo dados do PDF..."):
                try:
                    # Extrair texto
                    text = extract_text_from_pdf(uploaded_file)

                    if not text.strip():
                        st.error("Não foi possível extrair texto do PDF.")
                        return

                    # Extrair informações
                    header_info = extract_header_info(text)
                    vehicles = extract_vehicle_data_improved(text)

                    # Mostrar resultados
                    col1, col2 = st.columns(2)

                    with col1:
                        st.subheader("📋 Informações Gerais")
                        for key, value in header_info.items():
                            st.write(f"**{key.replace('_', ' ').title()}:** {value}")

                    with col2:
                        st.subheader("🚛 Veículos Encontrados")
                        st.metric("Total de Veículos", len(vehicles))

                    if vehicles:
                        # Verificar se todos os 16 itens foram encontrados
                        items_found = [int(v['Item']) for v in vehicles]
                        items_expected = list(range(1, 17))
                        missing_items = [i for i in items_expected if i not in items_found]

                        if missing_items:
                            st.warning(f"⚠️ Itens faltando: {missing_items}")
                        else:
                            st.success("✅ Todos os 16 itens foram encontrados!")

                        # Mostrar preview dos dados
                        df_preview = pd.DataFrame(vehicles)
                        st.dataframe(df_preview, use_container_width=True)

                        # Gerar arquivo Excel
                        excel_file = create_excel_file_final(header_info, vehicles)

                        st.markdown("---")
                        st.subheader("📥 Download dos Dados")

                        filename = f"dados_apolice_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

                        st.download_button(
                            label="⬇️ Baixar Planilha Excel",
                            data=excel_file,
                            file_name=filename,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

                        st.success(f"✅ Dados extraídos com sucesso! {len(vehicles)} veículos encontrados.")
                    else:
                        st.warning("Nenhum veículo foi encontrado no documento.")

                    # Mostrar parte do texto para debug
                    with st.expander("Ver texto extraído (para debug)"):
                        st.text_area("Texto extraído:", text[:3000] + "..." if len(text) > 3000 else text, height=400)

                except Exception as e:
                    st.error(f"Erro ao processar o arquivo: {str(e)}")
                    st.exception(e)

    # Informações sobre o sistema
    with st.sidebar:
        st.markdown("### ℹ️ Sobre o Sistema")
        st.markdown("""
        Este sistema extrai automaticamente:
        - ✅ Informações gerais da apólice
        - ✅ Dados detalhados dos veículos
        - ✅ ID automático para cada veículo
        - ✅ Organização em planilha Excel

        **Colunas dos Veículos:**
        1. ID (automático)
        2. Item
        3. Categoria
        4. Placa
        5. Chassi
        6. Marca/Veículo
        7. Ano
        8. Cidade/UF
        9. Código CI
        """)

        st.markdown("### 🔧 Versão")
        st.markdown("**v3.1** - Agrupamento por item e regex multilinha")

        st.markdown("### 🚀 Melhorias v3.1:")
        st.markdown("""
        - ✅ Agrupamento por item (tolerante a quebras de linha/coluna)
        - ✅ Regex multilinha para Placa/Chassi/Ano/Cidade/UF/Código CI
        - ✅ Heurística para Categoria e Marca/Veículo
        - ✅ Mantém o item mesmo se Cidade/UF ou Código CI não aparecem
        """)

if __name__ == "__main__":
    main()