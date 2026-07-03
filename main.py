import streamlit as st
import pandas as pd
import json
from google import genai
from google.genai import types
from pypdf import PdfReader
from docx import Document
from io import BytesIO

# Configuração da página do Streamlit para o Painel Completo
st.set_page_config(page_title="Painel de Carreira David", page_icon="💼", layout="wide")

# IMPORTANTE: Coloque a sua chave do Gemini aqui dentro das aspas!
API_KEY = st.secrets.get("GEMINI_API_KEY", "SUA_CHAVE_GEMINI_AQUI")

# Currículo Base fixado no sistema
CURRICULO_DAVID = """
DAVID MIRANDA GONÇALVES
Pires do Rio – GO | davideprd09@gmail.com | (64) 99245-4094
Disponibilidade imediata para mudança em qualquer região do Brasil | Presencial | Híbrido | Home Office

OBJETIVO PROFISSIONAL:
Analista Financeiro | Analista Fiscal | Tesouraria | Controladoria | Backoffice Financeiro | Processos Administrativos

RESUMO PROFISSIONAL:
Profissional com mais de 4 anos de experiência em rotinas financeiras, administrativas e operacionais, atuando com fluxo de caixa, contas a pagar e receber, conciliação bancária, emissão de notas fiscais, faturamento, controle documental, indicadores financeiros e relatórios gerenciais. Experiência na organização de processos, suporte a obrigações fiscais, emissão de DARF e relacionamento com clientes, fornecedores e órgãos públicos. Domínio de Excel Avançado para dashboards, automação e análise de dados. Vivência com ERP (TOTVS Protheus e Tron) e Power BI.

COMPETÊNCIAS TÉCNICAS:
Excel Avançado, Power BI, ERP (TOTVS Protheus e Tron), Fluxo de Caixa, Contas a Pagar e Receber, Conciliação Bancária, Emissão de Notas Fiscas, Faturamento, Relatórios Gerenciais, Indicadores Financeiros, Organização Documental, Escrita Fiscal, SQL (básico), Python (básico).
"""

# Lista de Cargos
LISTA_CARGOS = [
    "Analista Financeiro Pleno", "Analista Financeiro Júnior", "Analista de Tesouraria",
    "Analista Administrativo Financeiro", "Analista de Contas a Pagar", "Analista de Contas a Receber",
    "Analista de Faturamento", "Analista Fiscal Júnior", "Analista de Controladoria",
    "Analista de Custos", "Analista de Backoffice Financeiro", "Analista de Fluxo de Caixa",
    "Analista de Planejamento Financeiro", "Analista de Indicadores", "Analista de Processos",
    "Analista de Operações", "Analista de BI Financeiro", "Analista de Dados Júnior",
    "Analista Administrativo", "Analista de Crédito e Cobrança"
]

# --- MENU LATERAL DE NAVEGAÇÃO ---
st.sidebar.title("💼 Painel do David")
st.sidebar.markdown("Selecione a ferramenta abaixo:")
menu = st.sidebar.radio(
    "Navegação:",
    ["🔎 1. Buscar Vagas", "📊 2. Analisar Aderência", "🎯 3. Mapeador de Áreas", "📝 4. Atualizar Currículo"]
)

st.sidebar.markdown("---")
st.sidebar.info("💡 Central IA de Carreira v1.0 (2026)")

# ==========================================
# TELAS DO APLICATIVO
# ==========================================

# --- TELA 1: BUSCADOR DE VAGAS ---
if menu == "🔎 1. Buscar Vagas":
    st.title("🔎 Buscador Nacional de Vagas")
    st.info("⚠️ Buscando vagas de até 14 dias nos principais portais corporativos.")
    
    col_cargo, col_local = st.columns(2)
    with col_cargo:
        cargo_busca = st.selectbox("Escolha o cargo para buscar:", options=LISTA_CARGOS, key="main_busca_cargo")
    with col_local:
        local_busca = st.text_input("Região alvo:", value="Todo o Brasil", key="main_busca_local")
        
    if st.button("🔍 Procurar Vagas", use_container_width=True):
        if API_KEY == "SUA_CHAVE_GEMINI_AQUI":
            st.error("Configure sua chave de API do Gemini na linha 14.")
        else:
            with st.spinner("Procurando oportunidades recentes..."):
                try:
                    client = genai.Client(api_key=API_KEY)
                    prompt_busca = f"""
                    Você é um assistente de recrutamento com acesso em tempo real à internet brasileira em 2026.
                    Encontre de 5 a 8 vagas de emprego REAIS, ABERTAS e RECENTES publicadas no máximo há 14 dias no Brasil para o cargo: {cargo_busca} na região {local_busca}.
                    
                    Você deve responder estritamente com uma lista de objetos JSON. Não escreva nenhuma palavra ou caractere Markdown antes ou depois do JSON.
                    Cada objeto na lista deve ter exatamente as seguintes chaves textuais de forma simples, SEM USAR ASPAS dentro dos valores:
                    - "Vaga": Nome da vaga encontrado (remova aspas do nome se houver)
                    - "Empresa": Nome da empresa contratante
                    - "Local": Cidade/Estado da vaga
                    - "Modelo": Presencial, Híbrido ou Remoto
                    - "Salario": Valor oferecido ou uma estimativa de mercado
                    - "Dias": Há quantos dias foi publicada (apenas o número)
                    - "Site": O portal onde a vaga foi localizada (ex: LinkedIn, Gupy, Catho)
                    """
                    response = client.models.generate_content(model='gemini-2.5-flash', contents=prompt_busca, config=types.GenerateContentConfig(response_mime_type="application/json"))
                    dados_vagas = json.loads(response.text)
                    
                    st.success("Oportunidades encontradas!")
                    for idx, vaga in enumerate(dados_vagas):
                        with st.container():
                            st.markdown(f"#### 💼 {vaga.get('Vaga')} — *{vaga.get('Empresa')}*")
                            c1, c2, c3, c4 = st.columns(4)
                            c1.write(f"📍 **Local:** {vaga.get('Local')}")
                            c2.write(f"🏢 **Modelo:** {vaga.get('Modelo')}")
                            c3.write(f"💰 **Salário:** {vaga.get('Salario')}")
                            c4.write(f"🗓️ **Postada há:** {vaga.get('Dias')} dias")
                            
                            termo_pesquisa = f"vaga {vaga.get('Vaga')} {vaga.get('Empresa')} {vaga.get('Site')}"
                            st.text_input("Texto para pesquisar no Google:", value=termo_pesquisa, key=f"main_input_{idx}", disabled=True, label_visibility="collapsed")
                            st.markdown(f"🌐 *Plataforma: {vaga.get('Site')}*")
                            st.markdown("---")
                except Exception as e:
                    st.error(f"Erro na busca: {e}")

# --- TELA 2: ANALISADOR DE ADERÊNCIA ---
elif menu == "📊 2. Analisar Aderência":
    st.title("💼 Análise de Match do Recrutador Sênior")
    st.subheader("Cole a descrição da vaga desejada para avaliar o fit profissional")
    
    vaga_texto = st.text_area("Descrição Completa da Vaga:", height=300, placeholder="Cole os requisitos da vaga aqui...", key="main_analise_vaga")
    
    if st.button("🚀 Analisar Aderência", use_container_width=True):
        if not vaga_texto:
            st.warning("Cole o texto de uma vaga.")
        elif API_KEY == "SUA_CHAVE_GEMINI_AQUI":
            st.error("Configure sua chave de API do Gemini na linha 14.")
        else:
            with st.spinner("Analisando perfil com o recrutador veterano..."):
                try:
                    client = genai.Client(api_key=API_KEY)
                    instrucao = "Você é um recrutador sênior com 30 anos de experiência em RH de grandes empresas."
                    prompt = f"Cruze o Currículo:\n{CURRICULO_DAVID}\n\nCom a Vaga:\n{vaga_texto}\n\nRetorne as 7 seções estruturadas: 1. PERCENTUAL DE ADERÊNCIA, 2. PONTOS FORTES, 3. PONTOS A MELHORAR, 4. COMPETÊNCIAS FALTANTES, 5. CARTA DE APRESENTAÇÃO, 6. PERGUNTAS PROVÁVEIS, 7. RESPOSTAS SUGERIDAS."
                    response = client.models.generate_content(model='gemini-2.5-flash', contents=prompt, config=types.GenerateContentConfig(system_instruction=instrucao, temperature=0.7))
                    st.success("Análise concluível!")
                    st.markdown(response.text)
                except Exception as e:
                    st.error(f"Erro na análise: {e}")

# --- TELA 3: MAPEADOR DE CARREIRAS ---
elif menu == "🎯 3. Mapeador de Áreas":
    st.title("🎯 Mapeador de Oportunidades e Carreiras")
    st.subheader("Descubra novos nichos no mercado corporativo ideais para o seu perfil")
    
    if st.button("🔍 Mapear Minha Carreira", use_container_width=True):
        if API_KEY == "SUA_CHAVE_GEMINI_AQUI":
            st.error("Configure sua chave de API do Gemini na linha 14.")
        else:
            with st.spinner("Avaliando rotas alternativas de contratação..."):
                try:
                    client = genai.Client(api_key=API_KEY)
                    prompt = f"Analise o Currículo:\n{CURRICULO_DAVID}\n\nSugira: 1. 3 Novas áreas com fit corporativo, 2. Cargos específicos Júnior/Pleno, 3. Justificativa técnica baseada em dados/engenharia/finanças, 4. Palavras-chave para atrair o RH dessas novas áreas."
                    response = client.models.generate_content(model='gemini-2.5-flash', contents=prompt)
                    st.success("Mapeamento gerado!")
                    st.markdown(response.text)
                except Exception as e:
                    st.error(f"Erro: {e}")

# --- TELA 4: ATUALIZADOR DE CURRÍCULO (DOWNLOAD EM WORD) ---
elif menu == "📝 4. Atualizar Currículo":
    st.title("📝 Atualizador de Currículo Sênior")
    
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("### 📥 Enviar Dados Base")
        arquivo_pdf = st.file_uploader("Anexe seu currículo atual em PDF:", type=["pdf"])
        st.markdown("---")
        novas_infos = st.text_area("Digite novas competências, cursos ou experiências vividas:", height=200, placeholder="Ex: David, concluí um curso focado em Escrita Fiscal e KPIs...")
        btn_atualizar = st.button("✨ Otimizar Currículo com IA Sênior", use_container_width=True)
        
    with col2:
        st.markdown("### 📄 Arquivo Word Pronto para Download")
        if btn_atualizar:
            if not arquivo_pdf or not novas_infos:
                st.warning("Preencha o PDF e as novas informações.")
            elif API_KEY == "SUA_CHAVE_GEMINI_AQUI":
                st.error("Configure sua chave de API do Gemini na linha 14.")
            else:
                with st.spinner("Reestruturando documento profissional..."):
                    try:
                        leitor = PdfReader(arquivo_pdf)
                        texto_pdf = "".join([pagina.extract_text() + "\n" for pagina in leitor.pages])
                        
                        client = genai.Client(api_key=API_KEY)
                        prompt = f"Você é um especialista em RH com 30 anos de experiência. Atualize este currículo:\n{texto_pdf}\n\nInjetando de forma estratégica estas novidades:\n{novas_infos}\n\nRetorne apenas o texto final estruturado, sem comentários iniciais ou finais."
                        response = client.models.generate_content(model='gemini-2.5-flash', contents=prompt)
                        curriculo_texto = response.text
                        
                        st.success("currículo atualizado!")
                        st.text_area("Prévia:", value=curriculo_texto, height=250)
                       
# Geração matemática do arquivo Word (.docx)
                        doc = Document()
                        for linha in curriculo_texto.split('\n'):
                            doc.add_paragraph(linha)
                        buffer_word = BytesIO()
                        doc.save(buffer_word)
                        buffer_word.seek(0)
                        
                        st.download_button(
                            label="📥 Baixar Currículo em WORD (.docx)",
                            data=buffer_word,
                            file_name="David_Miranda_Curriculo_Otimizado.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True
                        )
                    except Exception as e:
                        st.error(f"Erro na geração do documento: {e}")
