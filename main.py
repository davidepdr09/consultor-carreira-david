import streamlit as st
import pandas as pd
import json
import time
import requests
from google import genai
from google.genai import types
from pypdf import PdfReader
from docx import Document
from io import BytesIO
from fpdf import FPDF

# Configuração da página do Streamlit para o Painel Completo
st.set_page_config(page_title="Painel de Carreira David", page_icon="💼", layout="wide")

# Bloco de segurança para funcionar localmente e na nuvem
try:
    API_KEY = st.secrets["GEMINI_API_KEY"]
except Exception:
    API_KEY = "SUA_CHAVE_REAL_DO_GEMINI_AQUI" # Cole sua chave real aqui para testar no PC

# Seu currículo atualizado fixado no sistema
CURRICULO_DAVID = """
DAVID MIRANDA GONÇALVES
Pires do Rio – GO | davideprd09@gmail.com | (64) 99245-4094
Disponibilidade imediata para mudança em qualquer região do Brasil | Presencial | Híbrido | Home Office

OBJETIVO PROFISSIONAL:
Analista Financeiro | Analista Administrativo | Analista Fiscal | Tesouraria | Controladoria | Backoffice Financeiro | Processos Administrativos 

RESUMO PROFISSIONAL:
Profissional com mais de 4 anos de experiência em rotinas financeiras, administrativas e operacionais, atuando com fluxo de caixa, contas a pagar e receber, conciliação bancária, emissão de notas fiscais, faturamento, controle documental, indicadores financeiros e relatórios gerenciais. 
Experiência na organização de processos, controle de prazos, validação de informações financeiras, suporte a obrigações fiscais, emissão de DARF e relacionamento com clientes, fornecedores, bancos, cartórios, Receita Federal, CREA e órgãos públicos. 
Domínio de Excel Avançado para construção de dashboards, automação de controles e análise de dados. Vivência com ERP (TOTVS Protheus e Tron), Power BI e melhoria contínua de processos. 
Perfil analítico, organizado, orientado a resultados e com facilidade para adaptação a novos sistemas, ambientes corporativos e demandas multidisciplinares. 

COMPETÊNCIAS TÉCNICAS:
Excel Avançado (Dashboards, Tabelas Dinâmicas, PROCX, PROCV, SOMASES), Power BI (Básico), ERP (TOTVS Protheus e Tron), Fluxo de Caixa, Contas a Pagar e Receber, Conciliação Bancária, Emissão de Notas Fiscais, Faturamento, Relatórios Gerenciais, Indicadores Financeiros, Organização Documental, Emissão de DARF, Análise de Dados, Utilização de ferramentas de IA, Rotinas Administrativas, Python (Intermediário) 

CURSOS COMPLEMENTARES:
Escrita Fiscal – Intitula Cursos – (Conclusão: Junho de 2026), Prevenção à Fraude Financeira – Intitula Cursos – (Conclusão: Junho de 2026), Analista Contábil – Intitula Cursos – (Conclusão: Maio de 2026), Contabilidade Empresarial – Intitula Cursos – (Conclusão: Maio de 2026), Contabilidade de Custos – Intitula Cursos – (Conclusão: Maio de 2026), Contabilidade Básica – Prime Cursos do Brasil – (Conclusão: Abril de 2026), Administração de Empresas – Prime Cursos do Brasil – (Conclusão: Abril de 2026), Auxiliar Administrativo – Prime Cursos do Brasil – (Conclusão: Abril de 2026), Segurança do Trabalho – FAMEESP – (Conclusão: Junho de 2021), 
"""

LISTA_CARGOS = [
    "Buscar Todos os Cargos",
    "Analista Financeiro Pleno", "Analista Financeiro Júnior", "Analista de Tesouraria",
    "Analista Administrativo Financeiro", "Analista de Contas a Pagar", "Analista de Contas a Receber",
    "Analista de Faturamento", "Analista Fiscal Júnior", "Analista de Controladoria",
    "Analista de Custos", "Analista de Backoffice Financeiro", "Analista de Fluxo de Caixa",
    "Analista de Planejamento Financeiro", "Analista de Indicadores", "Analista de Processos",
    "Analista de Operações", "Analista de BI Financeiro", "Analista de Dados Júnior",
    "Analista Administrativo", "Analista de Crédito e Cobrança"
]

# BANCO DE DADOS GEOGRÁFICO INTERNO - Estados e Cidades polos para Finanças
BANCO_GEOGRAFICO = {
    "TODOS": {"nome": "Todos os Estados", "cidades": ["Todas as Cidades"]},
    "GO": {"nome": "Goiás", "cidades": ["Todas as Cidades", "Pires do Rio", "Catalão", "Goiânia", "Anápolis", "Aparecida de Goiânia", "Rio Verde", "Itumbiara", "Jataí", "Formosa", "Luziânia", "Senador Canedo", "Caldas Novas"]},
    "MG": {"nome": "Minas Gerais", "cidades": ["Todas as Cidades", "Belo Horizonte", "Uberlândia", "Contagem", "Juiz de Fora", "Betim", "Montes Claros", "Uberaba", "Governador Valadares", "Ipatinga", "Sete Lagoas", "Divinópolis", "Poços de Caldas", "Pouso Alegre", "Araguari", "Patos de Minas"]},
    "SP": {"nome": "São Paulo", "cidades": ["Todas as Cidades", "São Paulo", "Campinas", "Guarulhos", "São Bernardo do Campo", "Santo André", "Osasco", "São José dos Campos", "Ribeirão Preto", "Sorocaba", "Santos", "Jundiaí", "Piracicaba", "Bauru", "Barueri", "Mogi das Cruzes"]},
    "RJ": {"nome": "Rio de Janeiro", "cidades": ["Todas as Cidades", "Rio de Janeiro", "Niterói", "Duque de Caxias", "São Gonçalo", "Nova Iguaçu", "Campos dos Goytacazes", "Petrópolis", "Volta Redonda", "Macaé"]},
    "PR": {"nome": "Paraná", "cidades": ["Todas as Cidades", "Curitiba", "Londrina", "Maringá", "Ponta Grossa", "Cascavel", "São José dos Pinhais", "Foz do Iguaçu", "Colombo", "Guarapuava"]},
    "RS": {"nome": "Rio Grande do Sul", "cidades": ["Todas as Cidades", "Porto Alegre", "Caxias do Sul", "Canoas", "Pelotas", "Santa Maria", "Gravataí", "Novo Hamburgo", "Passo Fundo", "Erechim"]},
    "SC": {"nome": "Santa Catarina", "cidades": ["Todas as Cidades", "Joinville", "Florianópolis", "Blumenau", "São José", "Chapecó", "Criciúma", "Itajaí", "Jaraguá do Sul", "Balneário Camboriú"]},
    "DF": {"nome": "Distrito Federal", "cidades": ["Todas as Cidades", "Brasília", "Taguatinga", "Ceilândia", "Águas Claras", "Guará"]},
    "MT": {"nome": "Mato Grosso", "cidades": ["Todas as Cidades", "Cuiabá", "Várzea Grande", "Rondonópolis", "Sinop", "Sorriso", "Lucas do Rio Verde", "Primavera do Leste"]},
    "MS": {"nome": "Mato Grosso do Sul", "cidades": ["Todas as Cidades", "Campo Grande", "Dourados", "Três Lagoas", "Corumbá", "Ponta Porã"]},
    "AM": {"nome": "Amazonas", "cidades": ["Todas as Cidades", "Manaus", "Coari", "Itacoatiatiara"]},
    "BA": {"nome": "Bahia", "cidades": ["Todas as Cidades", "Salvador", "Feira de Santana", "Vitória da Conquista", "Camaçari", "Itabuna", "Luís Eduardo Magalhães", "Barreiras"]},
    "CE": {"nome": "Ceará", "cidades": ["Todas as Cidades", "Fortaleza", "Caucaia", "Juazeiro do Norte", "Maracanaú", "Sobral"]},
    "ES": {"nome": "Espírito Santo", "cidades": ["Todas as Cidades", "Serra", "Vila Velha", "Cariacica", "Vitória", "Cachoeiro de Itapemirim", "Linhares"]},
    "MA": {"nome": "Maranhão", "cidades": ["Todas as Cidades", "São Luís", "Imperatriz", "Timon", "Caxias"]},
    "PA": {"nome": "Pará", "cidades": ["Todas as Cidades", "Belém", "Ananindeua", "Santarém", "Marabá", "Parauapebas", "Castanhal"]},
    "PB": {"nome": "Paraíba", "cidades": ["Todas as Cidades", "João Pessoa", "Campina Grande", "Santa Rita", "Patos"]},
    "PE": {"nome": "Pernambuco", "cidades": ["Todas as Cidades", "Recife", "Jaboatão dos Guararapes", "Olinda", "Caruaru", "Petrolina", "Paulista"]},
    "PI": {"nome": "Piauí", "cidades": ["Todas as Cidades", "Teresina", "Parnaíba", "Picos"]},
    "RN": {"nome": "Rio Grande do Norte", "cidades": ["Todas as Cidades", "Natal", "Mossoró", "Parnamirim", "Caicó"]},
    "RO": {"nome": "Rondônia", "cidades": ["Todas as Cidades", "Porto Velho", "Ji-Paraná", "Ariquemes", "Vilhena"]},
    "SE": {"nome": "Sergipe", "cidades": ["Todas as Cidades", "Aracaju", "Nossa Senhora do Socorro", "Lagarto"]},
    "TO": {"nome": "Tocantins", "cidades": ["Todas as Cidades", "Palmas", "Araguaína", "Gurupi"]},
    "AC": {"nome": "Acre", "cidades": ["Todas as Cidades", "Rio Branco", "Cruzeiro do Sul"]},
    "AL": {"nome": "Alagoas", "cidades": ["Todas as Cidades", "Maceió", "Arapiraca", "Rio Largo"]},
    "AP": {"nome": "Amapá", "cidades": ["Todas as Cidades", "Macapá", "Santana"]},
    "RO": {"nome": "Rondônia", "cidades": ["Todas as Cidades", "Porto Velho", "Ji-Paraná"]},
    "RR": {"nome": "Roraima", "cidades": ["Todas as Cidades", "Boa Vista"]}
}

# --- FUNÇÃO AUXILIAR PARA GERAR RELATÓRIO PDF ---
def gerar_pdf_vagas(dados, cargo, tempo, localizacao):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 16)
    pdf.cell(0, 10, f"Relatorio de Vagas - {cargo}", ln=True, align="C")
    pdf.set_font("Arial", "", 10)
    pdf.cell(0, 10, f"Filtro: {tempo} | Regiao: {localizacao} | Julho de 2026", ln=True, align="C")
    pdf.ln(5)
    
    for vaga in dados:
        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, f"Vaga: {vaga.get('Vaga', 'N/A')}", ln=True)
        pdf.set_font("Arial", "", 10)
        pdf.cell(0, 6, f"Empresa: {vaga.get('Empresa', 'N/A')}", ln=True)
        pdf.cell(0, 6, f"Cidade/Estado: {vaga.get('Local', 'N/A')}", ln=True)
        pdf.cell(0, 6, f"Modelo: {vaga.get('Modelo', 'N/A')} | Salario: {vaga.get('Salario', 'N/A')}", ln=True)
        pdf.cell(0, 6, f"Publicada ha: {vaga.get('Dias', 'N/A')} dias | Encontrada via: {vaga.get('Site', 'N/A')}", ln=True)
        
        termo = f"vaga {vaga.get('Vaga')} {vaga.get('Empresa')} {vaga.get('Site')}"
        pdf.set_font("Arial", "I", 9)
        pdf.cell(0, 6, f"Termo para colar no Google: {termo}", ln=True)
        pdf.ln(4)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(4)
        
    return pdf.output()

# --- MENU LATERAL DE NAVEGAÇÃO ---
st.sidebar.title("💼 Painel do David")
menu = st.sidebar.radio(
    "Navegação:",
    ["🔎 1. Buscar Vagas", "📊 2. Analisar Aderência", "🎯 3. Mapeador de Áreas", "📝 4. Atualizar Currículo"]
)
st.sidebar.markdown("---")
st.sidebar.info("💡 Central IA de Carreira v1.5")

# --- TELA 1: BUSCADOR COM GEOGRAFIA INTELIGENTE INDEPENDENTE ---
if menu == "🔎 1. Buscar Vagas":
    st.title("🔎 Buscador Nacional de Vagas")
    
    col_cargo, col_tempo = st.columns(2)
    with col_cargo:
        cargo_busca = st.selectbox("Escolha o cargo para buscar:", options=LISTA_CARGOS, key="main_busca_cargo")
    with col_tempo:
        tempo_busca = st.selectbox("Período de publicação:", options=["Últimas 24 horas", "Últimos 7 dias", "Últimos 14 dias"], index=2)
        
    col_est, col_cid = st.columns(2)
    with col_est:
        # LISTA TODOS OS ESTADOS DE FORMA SEGURA E IMEDIATA
        sigla_estado = st.selectbox(
            "Selecione o Estado (UF):", 
            options=list(BANCO_GEOGRAFICO.keys()), 
            format_func=lambda x: BANCO_GEOGRAFICO[x]["nome"],
            key="main_busca_uf"
        )
    with col_cid:
        # Espaço de entrada manual inteligente. Evita travar ou quebrar o formulário.
        if sigla_estado == "TODOS":
            cidade_busca = st.text_input("Selecione a Cidade:", value="Todas as Cidades", disabled=True, key="main_busca_cidade")
        else:
            cidade_busca = st.text_input("Digite o nome da Cidade (ou deixe em branco para buscar no estado todo):", placeholder="Ex: Pires do Rio, Belo Horizonte, Sao Paulo...", key="main_busca_cidade_input")
        
    # Estrutura a localização geográfica de forma perfeita para o prompt do Gemini
    if sigla_estado == "TODOS":
        texto_localizacao = "Todo o Brasil"
    elif not cidade_busca or cidade_busca.strip() == "" or cidade_busca == "Todas as Cidades":
        texto_localizacao = f"no Estado de {BANCO_GEOGRAFICO[sigla_estado]['nome']} (Qualquer Cidade)"
    else:
        texto_localizacao = f"na cidade de {cidade_busca.strip()} - {sigla_estado}"

    if st.button("🔍 Procurar Vagas", use_container_width=True):
        if API_KEY in ["SUA_CHAVE_REAL_DO_GEMINI_AQUI", ""]:
            st.error("Configure sua chave de API do Gemini na linha 17.")
        else:
            with st.spinner(f"Varrendo a internet buscando vagas {texto_localizacao}..."):
                try:
                    client = genai.Client(api_key=API_KEY)
                    
                    if cargo_busca == "Buscar Todos os Cargos":
                        lista_formatada = ", ".join(LISTA_CARGOS[1:])
                        prompt_busca = f"""
                        Você é um assistente de recrutamento com acesso em tempo real à internet brasileira em julho de 2026.
                        Sua tarefa é encontrar de 15 a 30 vagas de emprego REAIS, ABERTAS e RECENTES publicadas no Brasil para QUALQUER um dos seguintes cargos financeiros: [{lista_formatada}] focando na região: {texto_localizacao}.
                        
                        REGRA OBRIGATÓRIA DE TEMPO: Filtre estritamente vagas publicadas no seguinte período: {tempo_busca}.
                        Responda ESTRITAMENTE com uma lista de objetos JSON. Não escreva nenhuma palavra antes ou depois do JSON.
                        Chaves JSON obrigatórias: "Vaga", "Empresa", "Local", "Modelo", "Salario", "Dias", "Site".
                        """
                    else:
                        prompt_busca = f"""
                        Você é um assistente de recrutamento com acesso em tempo real à internet brasileira em julho de 2026.
                        Encontre de 5 a 8 vagas de emprego REAIS, ABERTAS e RECENTES publicadas no Brasil para o cargo: {cargo_busca} focado estritamente na região: {texto_localizacao}.
                        REGRA OBRIGATÓRIA DE TEMPO: Filtre estritamente vagas publicadas no período: {tempo_busca}.
                        Responda ESTRITAMENTE com uma lista de objetos JSON.
                        Chaves JSON obrigatórias: "Vaga", "Empresa", "Local", "Modelo", "Salario", "Dias", "Site".
                        """
                    
                    response = client.models.generate_content(model='gemini-2.5-flash', contents=prompt_busca, config=types.GenerateContentConfig(response_mime_type="application/json"))
                    dados_vagas = json.loads(response.text)
                    
                    if dados_vagas:
                        st.success(f"Sucesso! Encontradas {len(dados_vagas)} oportunidades corporativas.")
                        
                        pdf_bytes = gerar_pdf_vagas(dados_vagas, cargo_busca, tempo_busca, texto_localizacao)
                        st.download_button(
                            label="📥 Baixar Relatório de Vagas em PDF",
                            data=bytes(pdf_bytes),
                            file_name=f"Relatorio_Vagas_{cargo_busca.replace(' ', '_')}.pdf",
                            mime="application/pdf",
                            use_container_width=True
                        )
                        st.markdown("---")
                        
                        for idx, vaga in enumerate(dados_vagas):
                            with st.container():
                                st.markdown(f"#### 💼 {vaga.get('Vaga')} — *{vaga.get('Empresa')}*")
                                c1, c2, c3, c4 = st.columns(4)
                                c1.write(f"📍 **Cidade/Estado:** {vaga.get('Local')}")
                                c2.write(f"🏢 **Tipo de Vaga:** {vaga.get('Modelo')}")
                                c3.write(f"💰 **Salário Oferecido:** {vaga.get('Salario')}")
                                c4.write(f"🗓️ **Postada há:** {vaga.get('Dias')} dias")
                                termo_pesquisa = f"vaga {vaga.get('Vaga')} {vaga.get('Empresa')} {vaga.get('Site')}"
                                st.text_input("Texto para buscar no Google:", value=termo_pesquisa, key=f"main_input_{idx}", disabled=True, label_visibility="collapsed")
                                st.markdown(f"🌐 *Onde está disponível: Encontrada via {vaga.get('Site')}*")
                                st.markdown("---")
                    else:
                        st.warning("Nenhuma vaga recente encontrada para os filtros aplicados.")
                except Exception as e:
                    st.error(f"Erro no processamento das vagas: {e}")

# --- TELA 2: ANALISADOR DE ADERÊNCIA ---
elif menu == "📊 2. Analisar Aderência":
    st.title("💼 Análise de Match do Recrutador Sênior")
    st.subheader("Cole a descrição da vaga desejada para avaliar o fit profissional")
    vaga_texto = st.text_area("Descrição Completa da Vaga:", height=250, placeholder="Cole os requisitos da vaga aqui...", key="main_analise_vaga")
    
    if st.button("🚀 Analisar Aderência", use_container_width=True):
        if not vaga_texto:
            st.warning("Por favor, cole o texto de uma vaga.")
        elif API_KEY in ["SUA_CHAVE_REAL_DO_GEMINI_AQUI", ""]:
            st.error("Configure sua chave de API do Gemini na linha 17.")
        else:
            with st.spinner("Analisando perfil com o recrutador veterano..."):
                try:
                    client = genai.Client(api_key=API_KEY)
                    prompt_analise = f"""
                    Você é um recrutador sênior com 30 anos de experiência. Cruze o Currículo:\n{CURRICULO_DAVID}\n\nCom a Vaga:\n{vaga_texto}
                    Responda ESTRITAMENTE em formato JSON com as seguintes chaves textuais:
                    - "porcentagem": um número inteiro de 0 a 100 com o match
                    - "classificacao": texto escrito exatamente 'Alta', 'Média' ou 'Baixa'
                    - "pontos_fortes": texto com os pontos fortes encontrados
                    - "pontos_melhorar": texto com recomendações de ajustes e exemplos práticos para o currículo
                    - "competencias_faltantes": texto com o que falta no perfil
                    - "carta": texto completo da carta de apresentação personalizada
                    - "entrevista": texto estruturado contendo as 3 perguntas prováveis e as respostas sugeridas para o candidato
                    """

                    
                    response = client.models.generate_content(
                        model='gemini-2.5-flash', 
                        contents=prompt_analise,
                        config=types.GenerateContentConfig(response_mime_type="application/json")
                    )
                    
                    res = json.loads(response.text)
                    porcentagem = int(res.get("porcentagem", 0))
                    classificacao = res.get("classificacao", "Baixa")
                    
                    st.success("Análise concluída com sucesso!")
                    st.markdown("---")
                    
                    # Mostra os indicadores visuais que você pediu na tela de forma limpa e bonita
                    col_porcento, col_nivel = st.columns(2)
                    with col_porcento:
                        st.metric(label="🎯 Percentual de Aderência", value=f"{porcentagem}%")
                        st.progress(porcentagem / 100)
                    with col_nivel:
                        if classificacao == "Alta":
                            st.success(f"📈 Nível de Match: {classificacao}")
                        elif classificacao == "Média":
                            st.warning(f"📊 Nível de Match: {classificacao}")
                        else:
                            st.error(f"📉 Nível de Match: {classificacao}")
                            
                    st.markdown("### 2. 🟢 Pontos Fortes")
                    st.write(res.get("pontos_fortes"))
                    
                    st.markdown("### 3. 🛠️ Pontos a Melhorar / Ajustes no Currículo")
                    st.write(res.get("pontos_melhorar"))
                    
                    st.markdown("### 4. 🔍 Competências Faltantes")
                    st.write(res.get("competencias_faltantes"))
                    
                    st.markdown("### 5. ✉️ Carta de Apresentação Personalizada")
                    st.text_area("Copia a carta aqui:", value=res.get("carta"), height=250)
                    
                    st.markdown("### 6 e 7. 🗣️ Simulado de Entrevista (Perguntas e Respostas)")
                    st.write(res.get("entrevista"))
                    
                except Exception as e:
                    st.error(f"Erro ao processar a análise estruturada: {e}")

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
