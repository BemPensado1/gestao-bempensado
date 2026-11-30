import streamlit as st
import pandas as pd
import base64
from datetime import datetime
import psycopg2
from psycopg2.extras import RealDictCursor

st.set_page_config(page_title="Gestão Bem Pensado", page_icon="🧁", layout="wide")
# Limpeza visual: esconde cabeçalho, rodapé e menu padrão do Streamlit
st.markdown("""
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
    /* Ajuste fino para o fundo da página e do menu lateral */
    [data-testid="stAppViewContainer"] { background-color: #FDFBF7; }
    [data-testid="stSidebar"] { background-color: #F5EBE6; }
    </style>
    """, unsafe_allow_html=True)

# Exibe a logo do Bem Pensado no topo do menu lateral
try:
    st.sidebar.image("logo.png", use_container_width=True)
    st.sidebar.markdown("---")
except:
    pass # Caso a imagem ainda não tenha carregado, o sistema não trava

# Conexão segura com cache e reconexão automática
@st.cache_resource
def _connect_db():
    try:
        return psycopg2.connect(st.secrets["DB_URL"])
    except Exception as e:
        st.error("🚨 **ALERTA: Falha na Conexão com o Banco de Dados**")
        st.info("Verifique a variável `DB_URL` no Streamlit Secrets.")
        st.code(str(e))
        st.stop()

def init_connection():
    c = _connect_db()
    try:
        if c.closed != 0:
            _connect_db.clear()
            c = _connect_db()
        else:
            c.rollback()
    except Exception:
        _connect_db.clear()
        c = _connect_db()
    return c

conn = init_connection()

# Função para garantir que as tabelas existam
@st.cache_resource
def create_tables():
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS insumos (
            id SERIAL PRIMARY KEY, nome TEXT UNIQUE NOT NULL, unidade TEXT NOT NULL,
            preco_compra NUMERIC NOT NULL, peso_bruto NUMERIC NOT NULL, peso_liquido NUMERIC NOT NULL,
            fator_correcao NUMERIC NOT NULL, custo_real_unitario NUMERIC NOT NULL,
            estoque_atual NUMERIC DEFAULT 0, estoque_minimo NUMERIC DEFAULT 0
        )
    """)
    cursor.execute("CREATE TABLE IF NOT EXISTS custos_fixos (id SERIAL PRIMARY KEY, nome TEXT UNIQUE NOT NULL, valor_mensal NUMERIC NOT NULL)")
    cursor.execute("CREATE TABLE IF NOT EXISTS config_negocio (id SERIAL PRIMARY KEY, horas_trabalhadas_mes NUMERIC DEFAULT 160, dias_trabalhados_mes NUMERIC DEFAULT 22)")
    cursor.execute("INSERT INTO config_negocio (id, horas_trabalhadas_mes, dias_trabalhados_mes) VALUES (1, 160, 22) ON CONFLICT (id) DO NOTHING")
    cursor.execute("CREATE TABLE IF NOT EXISTS taxas_pagamento (id SERIAL PRIMARY KEY, nome TEXT UNIQUE NOT NULL, taxa_percentual NUMERIC NOT NULL, prazo_recebimento_dias INTEGER DEFAULT 1)")
    cursor.execute("CREATE TABLE IF NOT EXISTS receitas (id SERIAL PRIMARY KEY, nome TEXT UNIQUE NOT NULL, rendimento NUMERIC NOT NULL, tempo_preparo_minutos NUMERIC NOT NULL, modo_preparo TEXT, imagem_base64 TEXT)")
    cursor.execute("CREATE TABLE IF NOT EXISTS receita_itens (id SERIAL PRIMARY KEY, receita_id INTEGER NOT NULL REFERENCES receitas(id) ON DELETE CASCADE, insumo_id INTEGER NOT NULL REFERENCES insumos(id), quantidade NUMERIC NOT NULL)")
    cursor.execute("CREATE TABLE IF NOT EXISTS fluxo_caixa (id SERIAL PRIMARY KEY, data TEXT NOT NULL, tipo TEXT NOT NULL, categoria TEXT NOT NULL, descricao TEXT, valor NUMERIC NOT NULL)")
    conn.commit()

create_tables()

# --- MENU ---
menu = st.sidebar.radio(
    "Navegação",
    [
        "🏠 Início", 
        "📦 Insumos", 
        "🏢 Custos Fixos", 
        "📝 Fichas Técnicas", 
        "💲 Precificação por CMV", 
        "📈 Precificação por Markup", 
        "📋 Preços Oficiais", 
        "🛒 Estoque & Compras", 
        "💸 Fluxo de Caixa", 
        "📊 Ponto de Equilíbrio & DRE"
    ]
)
st.sidebar.markdown("---")
st.sidebar.subheader("🔒 Segurança")

if st.sidebar.button("💾 Preparar Backup", use_container_width=True):
    with st.spinner("Empacotando todo o sistema..."):
        try:
            import io
            
            # Busca as tabelas no banco de dados
            query_tabelas = "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public'"
            df_tabelas = pd.read_sql(query_tabelas, conn)
            
            # Cria o Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                for tabela in df_tabelas['table_name']:
                    df_temp = pd.read_sql(f"SELECT * FROM {tabela}", conn)
                    
                    # A MÁGICA: Converte tudo para texto para o Excel não travar
                    df_temp = df_temp.astype(str)
                    
                    nome_aba = tabela[:31] 
                    df_temp.to_excel(writer, index=False, sheet_name=nome_aba)
            
            # Guarda o arquivo pronto na memória do sistema
            st.session_state['arquivo_backup'] = output.getvalue()
            
        except Exception as e:
            st.sidebar.error(f"Erro ao gerar: {e}")

# Se o arquivo estiver pronto, o botão de baixar aparece e fica fixo!
if 'arquivo_backup' in st.session_state:
    st.sidebar.success("Arquivo pronto!")
    st.sidebar.download_button(
        label="📥 Clique para Baixar o Excel",
        data=st.session_state['arquivo_backup'],
        file_name="Backup_Completo_Bem_Pensado.xlsx",
        mime="application/vnd.ms-excel",
        use_container_width=True,
        type="primary"
    )

if menu == "🏠 Início":
    st.title("🧁 Sistema de Gestão Bem Pensado")
    st.write("Bem-vinda ao seu centro de controle! Selecione uma opção no menu lateral para gerir as suas receitas e custos.")# Funções auxiliares
def run_query(query, params=()):
    global conn
    try:
        if conn.closed != 0:
            conn = init_connection()
        with conn.cursor() as cur:
            cur.execute(query, params)
        conn.commit()
        st.cache_data.clear()
    except (psycopg2.OperationalError, psycopg2.InterfaceError):
        _connect_db.clear()
        conn = init_connection()
        with conn.cursor() as cur:
            cur.execute(query, params)
        conn.commit()
        st.cache_data.clear()
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise

@st.cache_data(ttl=30, show_spinner=False)
def fetch_data(query, params=()):
    global conn
    if isinstance(params, list):
        params = tuple(params)
    try:
        if conn.closed != 0:
            conn = init_connection()
        return pd.read_sql_query(query, conn, params=params)
    except Exception:
        try:
            conn.rollback()
            return pd.read_sql_query(query, conn, params=params)
        except Exception:
            _connect_db.clear()
            conn = init_connection()
            return pd.read_sql_query(query, conn, params=params)

# --- MÓDULOS ---

if menu == "📦 Insumos":
    st.header("Cadastro de Insumos & Fator de Correção")
    
    col1, col2 = st.columns(2)
    
    with col1:
        with st.form("form_insumo", clear_on_submit=True):
            f_col1, f_col2 = st.columns(2)
            
            with f_col1:
                nome = st.text_input("Nome do Insumo")
                marca = st.text_input("Marca (Ex: Italac, Moça)")
                preco = st.number_input("Preço Pago (R$)", min_value=0.01)
                peso_liquido = st.number_input("Qtd Real Aproveitada (g, ml, un)", min_value=0.01)
                
            with f_col2:
                unidade = st.selectbox("Unidade de Uso", ["g", "ml", "unid"])
                peso_bruto = st.number_input("Qtd Total Comprada (g, ml, un)", min_value=0.01)
                est_atual = st.number_input("Estoque Atual", min_value=0.0)
            
            if st.form_submit_button("Cadastrar Insumo"):
                if not nome.strip():
                    st.warning("Digite o nome do insumo antes de salvar.")
                else:
                    try:
                        fc = peso_bruto / peso_liquido
                        custo_real = (preco / peso_bruto) * fc

                        query = "INSERT INTO insumos (nome, marca, unidade, preco_compra, peso_bruto, peso_liquido, fator_correcao, custo_real_unitario, estoque_atual) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)"
                        run_query(query, (nome.strip(), marca.strip(), unidade, preco, peso_bruto, peso_liquido, fc, custo_real, est_atual))

                        st.success("Salvo com sucesso!")
                        st.rerun()
                    except psycopg2.errors.UniqueViolation:
                        st.error(f"Já existe um insumo cadastrado com o nome '{nome.strip()}'. Use a área de edição abaixo para atualizar o preço.")
                    except Exception as e:
                        st.error(f"Erro ao salvar insumo: {e}")

    with col2:
        # Puxa os dados incluindo o preço para exibir na tabela
        df_ins = fetch_data("SELECT id, nome, marca, preco_compra, custo_real_unitario FROM insumos ORDER BY nome")
        
        if not df_ins.empty:
            # Lista de pesquisa mostrando APENAS o nome do insumo
            pesquisa = st.selectbox(
                "🔍 Buscar Insumo na Tabela:", 
                df_ins['nome'].tolist(),
                index=None,
                placeholder="Pesquisar insumo..."
            )
            
            # Filtra a tabela
            if pesquisa:
                df_filtrado = df_ins[df_ins['nome'] == pesquisa]
            else:
                df_filtrado = df_ins
                
            # Exibe a tabela configurada com o Preço Pago aparecendo apenas aqui
            st.dataframe(
                df_filtrado, 
                column_config={
                    "id": None, # Esconde o ID para ficar mais limpo
                    "nome": "Insumo",
                    "marca": "Marca",
                    "preco_compra": st.column_config.NumberColumn("Preço Pago (R$)", format="R$ %.2f"),
                    "custo_real_unitario": st.column_config.NumberColumn("Custo Unitário (R$)", format="R$ %.4f")
                },
                hide_index=True, 
                use_container_width=True
            )
        else:
            st.info("Nenhum insumo cadastrado ainda.")

    # --- NOVA ÁREA: EDITAR E EXCLUIR ---
    st.markdown("---")
    st.subheader("✏️ Atualizar ou Excluir Insumos")
    st.info("💡 Se você atualizar o preço aqui, TODAS as Fichas Técnicas que usam este ingrediente serão recalculadas automaticamente!")

    # Adicionado o 'estoque_atual' na busca do banco de dados
    df_edit = fetch_data("SELECT id, nome, preco_compra, peso_bruto, peso_liquido, marca, estoque_atual FROM insumos ORDER BY nome")
    
    if not df_edit.empty:
        opcoes = [""] + df_edit.apply(lambda row: f"{row['id']} - {row['nome']} ({row['marca']})", axis=1).tolist()
        selecao = st.selectbox("Selecione o Insumo:", opcoes)
        
        if selecao != "":
            insumo_id = int(selecao.split(" - ")[0])
            dados_atuais = df_edit[df_edit['id'] == insumo_id].iloc[0]
            
            with st.form("form_editar"):
                e_col1, e_col2 = st.columns(2)
                with e_col1:
                    novo_preco = st.number_input("Novo Preço Pago (R$)", value=float(dados_atuais['preco_compra']), min_value=0.01)
                    novo_pb = st.number_input("Novo Peso Total Comprado", value=float(dados_atuais['peso_bruto']), min_value=0.01)
                with e_col2:
                    novo_pl = st.number_input("Novo Peso Real Aproveitado", value=float(dados_atuais['peso_liquido']), min_value=0.01)
                    # Novo campo para editar o estoque atual
                    estoque_bd = dados_atuais['estoque_atual']
                    novo_estoque = st.number_input("Novo Estoque Atual", value=float(estoque_bd) if pd.notna(estoque_bd) else 0.0, min_value=0.0)
                    
                st.markdown("---")
                btn1, btn2 = st.columns(2)
                with btn1:
                    if st.form_submit_button("💾 Salvar Alterações"):
                        novo_fc = novo_pb / novo_pl
                        novo_custo = (novo_preco / novo_pb) * novo_fc
                        
                        # A query de atualização agora inclui o estoque_atual
                        query_upd = "UPDATE insumos SET preco_compra=%s, peso_bruto=%s, peso_liquido=%s, fator_correcao=%s, custo_real_unitario=%s, estoque_atual=%s WHERE id=%s"
                        run_query(query_upd, (novo_preco, novo_pb, novo_pl, novo_fc, novo_custo, novo_estoque, insumo_id))
                        st.success("Atualizado com sucesso!")
                        st.rerun()
                with btn2:
                    if st.form_submit_button("🗑️ Excluir Insumo Permanentemente"):
                        run_query("DELETE FROM insumos WHERE id=%s", (insumo_id,))
                        st.success("Insumo excluído!")
                        st.rerun()
if menu == "🏢 Custos Fixos":
    st.header("Gestão de Custos Fixos")
    
    try:
        df_cf = pd.read_sql("SELECT id, nome, valor_mensal FROM custos_fixos ORDER BY nome", conn)
    except:
        try:
            conn.rollback()
        except:
            pass
        df_cf = pd.DataFrame()

    if not df_cf.empty and 'valor_mensal' in df_cf.columns:
        st.metric("Total Custos Fixos", f"R$ {df_cf['valor_mensal'].sum():.2f}")
        
        st.subheader("📋 Custos Cadastrados")
        st.dataframe(
            df_cf[['nome', 'valor_mensal']], 
            column_config={
                "nome": "Custo Fixo",
                "valor_mensal": st.column_config.NumberColumn("Valor Mensal (R$)", format="R$ %.2f")
            },
            hide_index=True,
            use_container_width=True
        )
    else:
        st.metric("Total Custos Fixos", "R$ 0.00")
        st.info("Nenhum custo fixo cadastrado ainda.")

    # --- NOVA ÁREA: EDITAR CUSTO FIXO ---
    st.markdown("---")
    st.subheader("✏️ Atualizar ou Excluir Custo Fixo")

    if not df_cf.empty:
        opcoes_cf = [""] + df_cf.apply(lambda row: f"{row['id']} - {row['nome']} (R$ {row['valor_mensal']:.2f})", axis=1).tolist()
        selecao_cf = st.selectbox("Selecione o Custo para Editar ou Excluir:", opcoes_cf)
        
        if selecao_cf != "":
            cf_id = int(selecao_cf.split(" - ")[0])
            dados_cf = df_cf[df_cf['id'] == cf_id].iloc[0]
            
            with st.form("form_editar_cf"):
                novo_nome_cf = st.text_input("Nome do Custo", value=str(dados_cf['nome']))
                novo_valor_cf = st.number_input("Novo Valor Mensal (R$)", value=float(dados_cf['valor_mensal']), min_value=0.01)
                
                st.markdown("---")
                b_col1, b_col2 = st.columns(2)
                with b_col1:
                    if st.form_submit_button("💾 Salvar Alterações"):
                        try:
                            cursor = conn.cursor()
                            cursor.execute("UPDATE custos_fixos SET nome=%s, valor_mensal=%s WHERE id=%s", (novo_nome_cf, novo_valor_cf, cf_id))
                            conn.commit()
                            st.success("Custo fixo atualizado com sucesso!")
                            st.rerun()
                        except Exception as ex:
                            try:
                                conn.rollback()
                            except:
                                pass
                            st.error(f"Erro ao atualizar: {ex}")
                with b_col2:
                    if st.form_submit_button("🗑️ Excluir Permanentemente"):
                        try:
                            cursor = conn.cursor()
                            cursor.execute("DELETE FROM custos_fixos WHERE id=%s", (cf_id,))
                            conn.commit()
                            st.success("Custo fixo excluído!")
                            st.rerun()
                        except Exception as ex:
                            try:
                                conn.rollback()
                            except:
                                pass
                            st.error(f"Erro ao excluir: {ex}")
    else:
        st.info("Não há custos disponíveis para edição.")

elif menu == "📝 Fichas Técnicas":
    # Criamos colunas para colocar o botão de limpar ao lado do título
    col_tit1, col_tit2 = st.columns([3, 1])
    with col_tit1:
        st.header("Montagem das Fichas Técnicas")
    with col_tit2:
        st.write("") 
        def limpar_dados():
            st.session_state["input_nome_receita_unico"] = ""
            st.session_state["input_rendimento_unico"] = 1.0
            st.session_state["input_peso_total_unico"] = 1000.0
            st.session_state["input_tempo_unico"] = 60
            st.session_state["input_anotacoes_unico"] = ""
            st.session_state["chk_virar_insumo_unico"] = False
            st.session_state.itens_receita = []
            if "editor_itens_receita_unico" in st.session_state:
                del st.session_state["editor_itens_receita_unico"]
        
        st.button("✨ Nova Receita / Limpar", on_click=limpar_dados, use_container_width=True, key="btn_limpar_receita_topo")
           
    try:
        cursor = conn.cursor()
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS receitas (
                id SERIAL PRIMARY KEY,
                nome TEXT UNIQUE,
                rendimento_unidades NUMERIC DEFAULT 1.0,
                peso_total_g NUMERIC DEFAULT 1000.0,
                tempo_preparo_minutos NUMERIC DEFAULT 60,
                anotacoes TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS receita_itens (
                id SERIAL PRIMARY KEY,
                receita_id INTEGER REFERENCES receitas(id) ON DELETE CASCADE,
                insumo_id INTEGER REFERENCES insumos(id),
                quantidade_usada NUMERIC DEFAULT 0
            );
        """)
        
        cursor.execute("ALTER TABLE receitas ADD COLUMN IF NOT EXISTS rendimento_unidades NUMERIC DEFAULT 1.0;")
        cursor.execute("ALTER TABLE receitas ADD COLUMN IF NOT EXISTS peso_total_g NUMERIC DEFAULT 1000.0;")
        cursor.execute("ALTER TABLE receitas ADD COLUMN IF NOT EXISTS tempo_preparo_minutos NUMERIC DEFAULT 60;")
        cursor.execute("ALTER TABLE receitas ADD COLUMN IF NOT EXISTS anotacoes TEXT DEFAULT '';")
        cursor.execute("ALTER TABLE receita_itens ADD COLUMN IF NOT EXISTS quantidade_usada NUMERIC DEFAULT 0;")
        conn.commit()
    except Exception:
        try:
            conn.rollback()
        except:
            pass

    nome_receita = st.text_input("Nome da Receita / Produto (Ex: Brownie Tradicional)", key="input_nome_receita_unico")
    
    col_r1, col_r2, col_r3 = st.columns(3)
    with col_r1:
        rendimento = st.number_input("Rendimento (Quantas unidades rende?)", min_value=1.0, value=1.0, key="input_rendimento_unico")
    with col_r2:
        peso_total = st.number_input("Peso Total Final (em g ou ml)", min_value=0.1, value=1000.0, key="input_peso_total_unico")
    with col_r3:
        tempo_preparo = st.number_input("Tempo de Preparo (minutos)", min_value=1, value=60, key="input_tempo_unico")

    anotacoes = st.text_area("📝 Anotações e Lembretes da Receita", key="input_anotacoes_unico", placeholder="Ex: Assar a 180 graus, usar a fita marsala na caixa...")

    virar_insumo = st.checkbox(
        "🧩 Salvar/atualizar também como Insumo (Sub-receita / Base)",
        key="chk_virar_insumo_unico"
    )

    st.markdown("---")
    st.subheader("🛒 Selecionar Insumos para a Receita")

    try:
        df_insumos_ft = pd.read_sql("SELECT id, nome, marca, unidade, custo_real_unitario FROM insumos ORDER BY nome", conn)
    except:
        try:
            conn.rollback()
        except:
            pass
        df_insumos_ft = pd.DataFrame()

    if df_insumos_ft.empty:
        st.warning("⚠️ Cadastre seus insumos na aba 'Insumos' antes de montar as fichas técnicas!")
    else:
        if 'itens_receita' not in st.session_state:
            st.session_state.itens_receita = []

        col_sel1, col_sel2, col_sel3 = st.columns([3, 2, 1])
        with col_sel1:
            insumo_escolhido = st.selectbox(
                "Insumo", 
                df_insumos_ft.apply(lambda r: f"{r['id']} - {r['nome']} ({r['marca']})", axis=1).tolist(),
                key="select_insumo_ft_unico"
            )
        with col_sel2:
            qtd_usada = st.number_input("Qtd usada (g, ml ou un)", min_value=0.01, value=100.0, key="input_qtd_usada_unico")
        with col_sel3:
            st.write("")
            st.write("")
            if st.button("➕ Adicionar", key="btn_add_insumo_unico"):
                ins_id = int(insumo_escolhido.split(" - ")[0])
                st.session_state.itens_receita.append({"insumo_id": ins_id, "quantidade": qtd_usada})
                st.success("Item adicionado à lista!")

        if st.session_state.itens_receita:
            st.write("### 📋 Ingredientes Adicionados nesta Receita:")
            
            lista_tabela = []
            for item in st.session_state.itens_receita:
                dados_ins = df_insumos_ft[df_insumos_ft['id'] == item['insumo_id']].iloc[0]
                lista_tabela.append({
                    "id_oculto": item['insumo_id'],
                    "Insumo": dados_ins['nome'],
                    "Marca": dados_ins['marca'],
                    "Qtd Usada": float(item['quantidade']),
                    "Unidade": dados_ins['unidade'],
                    "Custo Parcial (R$)": float(dados_ins['custo_real_unitario'] * item['quantidade']),
                    "custo_base": float(dados_ins['custo_real_unitario'])
                })

            df_tabela = pd.DataFrame(lista_tabela)

            df_editado = st.data_editor(
                df_tabela,
                column_config={
                    "id_oculto": None, 
                    "custo_base": None,
                    "Insumo": st.column_config.Column(disabled=True),
                    "Marca": st.column_config.Column(disabled=True),
                    "Unidade": st.column_config.Column(disabled=True),
                    "Custo Parcial (R$)": st.column_config.NumberColumn(disabled=True, format="R$ %.2f"),
                    "Qtd Usada": st.column_config.NumberColumn("Qtd Usada (✏️ Edite aqui)", min_value=0.01)
                },
                hide_index=True,
                use_container_width=True,
                key="editor_itens_receita_unico"
            )

            mudou = False
            custo_total_receita = 0.0
            novos_itens = []

            for index, row in df_editado.iterrows():
                qtd_editada = row['Qtd Usada']
                qtd_original = df_tabela.iloc[index]['Qtd Usada']
                
                if qtd_editada != qtd_original:
                    mudou = True
                
                custo_total_receita += (row['custo_base'] * qtd_editada)
                novos_itens.append({"insumo_id": row['id_oculto'], "quantidade": qtd_editada})

            if mudou:
                st.session_state.itens_receita = novos_itens
                if "editor_itens_receita_unico" in st.session_state:
                    del st.session_state["editor_itens_receita_unico"]
                st.rerun()

        if len(st.session_state.itens_receita) > 0:
            st.markdown("---")
            ids_na_memoria = tuple([item["insumo_id"] for item in st.session_state.itens_receita])
            
            if ids_na_memoria:
                df_nomes_banco = pd.read_sql("SELECT id, nome FROM insumos WHERE id IN %s", conn, params=(ids_na_memoria,))
                dicionario_nomes = dict(zip(df_nomes_banco['id'], df_nomes_banco['nome']))
                
                col_del1, col_del2 = st.columns([3, 1])
                with col_del1:
                    posicoes = list(range(len(st.session_state.itens_receita)))
                    
                    def formatar_nome_dropdown(i):
                        id_insumo = st.session_state.itens_receita[i]["insumo_id"]
                        nome_insumo = dicionario_nomes.get(id_insumo, "Desconhecido")
                        qtd = st.session_state.itens_receita[i]["quantidade"]
                        return f"Linha {i+1}: {nome_insumo} (Qtd: {qtd})"
                        
                    item_escolhido = st.selectbox("Qual ingrediente deseja remover?", posicoes, format_func=formatar_nome_dropdown)
                    
                with col_del2:
                    st.write("") 
                    if st.button("🗑️ Remover Escolhido", use_container_width=True):
                        st.session_state.itens_receita.pop(item_escolhido)
                        if "editor_itens_receita_unico" in st.session_state:
                            del st.session_state["editor_itens_receita_unico"]
                        st.rerun()
            st.markdown("---")
            
            st.metric("💰 Custo Total de Produção da Receita", f"R$ {custo_total_receita:.2f}")
            st.metric("🍰 Custo por Unidade / Porção", f"R$ {custo_total_receita / rendimento:.2f}")

            if st.button("💾 Salvar Ficha Técnica Completa", key="btn_salvar_receita_definitivo"):
                if nome_receita.strip() == "":
                    st.error("Por favor, preencha o Nome da Receita antes de salvar.")
                else:
                    try:
                        custo_para_salvar = 0.0
                        mapa_custos = dict(zip(df_insumos_ft['id'], df_insumos_ft['custo_real_unitario']))
                        for item in st.session_state.itens_receita:
                            custo_unit_item = float(mapa_custos.get(item['insumo_id'], 0.0))
                            custo_para_salvar += custo_unit_item * float(item['quantidade'])

                        cursor = conn.cursor()
                        cursor.execute("""
                            INSERT INTO receitas (nome, rendimento_unidades, peso_total_g, tempo_preparo_minutos, anotacoes) 
                            VALUES (%s, %s, %s, %s, %s)
                            ON CONFLICT (nome) DO UPDATE 
                            SET rendimento_unidades = EXCLUDED.rendimento_unidades, 
                                peso_total_g = EXCLUDED.peso_total_g,
                                tempo_preparo_minutos = EXCLUDED.tempo_preparo_minutos,
                                anotacoes = EXCLUDED.anotacoes
                            RETURNING id;
                        """, (nome_receita, rendimento, peso_total, tempo_preparo, anotacoes))
                        rec_id = cursor.fetchone()[0]

                        cursor.execute("DELETE FROM receita_itens WHERE receita_id = %s", (rec_id,))

                        for item in st.session_state.itens_receita:
                            cursor.execute("""
                                INSERT INTO receita_itens (receita_id, insumo_id, quantidade_usada)
                                VALUES (%s, %s, %s)
                            """, (rec_id, item['insumo_id'], item['quantidade']))

                        if virar_insumo and float(peso_total) > 0:
                            nome_insumo_base = f"[BASE] {nome_receita.strip()}"
                            custo_total_float = float(custo_para_salvar)
                            peso_float = float(peso_total)
                            custo_unit_base = custo_total_float / peso_float

                            cursor.execute("SELECT id FROM insumos WHERE nome = %s LIMIT 1", (nome_insumo_base,))
                            ins_existente = cursor.fetchone()

                            if ins_existente:
                                cursor.execute("""
                                    UPDATE insumos
                                    SET custo_real_unitario = %s,
                                        preco_compra = %s,
                                        peso_bruto = %s,
                                        peso_liquido = %s,
                                        fator_correcao = %s,
                                        marca = %s
                                    WHERE id = %s
                                """, (custo_unit_base, custo_total_float, peso_float, peso_float, 1.0, "Produção Própria", ins_existente[0]))
                            else:
                                cursor.execute("""
                                    INSERT INTO insumos (nome, marca, unidade, custo_real_unitario, preco_compra, peso_bruto, peso_liquido, fator_correcao)
                                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                                """, (nome_insumo_base, "Produção Própria", "g", custo_unit_base, custo_total_float, peso_float, peso_float, 1.0))

                        conn.commit()
                        st.session_state.itens_receita = []
                        if "editor_itens_receita_unico" in st.session_state:
                            del st.session_state["editor_itens_receita_unico"]
                        st.rerun()
                    except Exception as err:
                        try:
                            conn.rollback()
                        except:
                            pass
                        st.error(f"Erro ao salvar ficha técnica: {err}")

# === ÁREA PARA VISUALIZAR AS RECEITAS SALVAS ===
    st.markdown("---")
    st.subheader("📖 As Minhas Receitas Salvas")
    
    def preparar_edicao(nome, rend, peso, tempo, anotacoes, itens):
        st.session_state["input_nome_receita_unico"] = nome
        st.session_state["input_rendimento_unico"] = float(rend) if pd.notna(rend) else 1.0
        st.session_state["input_peso_total_unico"] = float(peso) if pd.notna(peso) else 1000.0
        st.session_state["input_tempo_unico"] = int(tempo) if pd.notna(tempo) else 60
        st.session_state["input_anotacoes_unico"] = str(anotacoes) if pd.notna(anotacoes) else ""
        st.session_state["chk_virar_insumo_unico"] = False
        st.session_state.itens_receita = itens
        if "editor_itens_receita_unico" in st.session_state:
            del st.session_state["editor_itens_receita_unico"]

    def preparar_duplicacao(nome, rend, peso, tempo, anotacoes, itens):
        st.session_state["input_nome_receita_unico"] = f"{nome} (Cópia)"
        st.session_state["input_rendimento_unico"] = float(rend) if pd.notna(rend) else 1.0
        st.session_state["input_peso_total_unico"] = float(peso) if pd.notna(peso) else 1000.0
        st.session_state["input_tempo_unico"] = int(tempo) if pd.notna(tempo) else 60
        st.session_state["input_anotacoes_unico"] = str(anotacoes) if pd.notna(anotacoes) else ""
        st.session_state["chk_virar_insumo_unico"] = False
        st.session_state.itens_receita = itens
        if "editor_itens_receita_unico" in st.session_state:
            del st.session_state["editor_itens_receita_unico"]

    try:
        df_receitas = pd.read_sql("SELECT id, nome, rendimento_unidades, peso_total_g, tempo_preparo_minutos, anotacoes FROM receitas ORDER BY nome", conn)
    except Exception:
        df_receitas = pd.DataFrame()
        
    if not df_receitas.empty:
        receita_selecionada = st.selectbox("Pesquisar receita salva:", df_receitas['nome'].tolist(), index=None, placeholder="Escolha uma receita para visualizar...")
        
        if receita_selecionada:
            dados_rec = df_receitas[df_receitas['nome'] == receita_selecionada].iloc[0]
            
            query_itens = """
                SELECT ri.insumo_id, i.nome as "Insumo", i.marca as "Marca", ri.quantidade_usada as "Qtd Usada", 
                       i.unidade as "Unidade", i.custo_real_unitario,
                       (ri.quantidade_usada * i.custo_real_unitario) as "Custo Parcial"
                FROM receita_itens ri
                JOIN insumos i ON ri.insumo_id = i.id
                WHERE ri.receita_id = %s
            """
            try:
                df_itens_salvos = pd.read_sql(query_itens, conn, params=(int(dados_rec['id']),))
                
                if not df_itens_salvos.empty:
                    custo_total = df_itens_salvos['Custo Parcial'].sum()
                    custo_unidade = custo_total / float(dados_rec['rendimento_unidades'])
                    
                    st.write(f"**Rendimento:** {dados_rec['rendimento_unidades']} | **Tempo:** {dados_rec.get('tempo_preparo_minutos', 60)} min | **Peso:** {dados_rec['peso_total_g']}g")
                    if pd.notna(dados_rec.get('anotacoes')) and dados_rec['anotacoes'] != "":
                        st.info(f"📝 **Anotações:** {dados_rec['anotacoes']}")
                    
                    st.dataframe(
                        df_itens_salvos,
                        column_config={
                            "insumo_id": None, 
                            "custo_real_unitario": None, 
                            "Custo Parcial": st.column_config.NumberColumn("Custo Parcial (R$)", format="R$ %.2f"),
                            "Qtd Usada": st.column_config.NumberColumn("Qtd Usada", format="%.2f")
                        },
                        hide_index=True,
                        use_container_width=True
                    )
                    
                    itens_para_editar = [{"insumo_id": int(row['insumo_id']), "quantidade": float(row['Qtd Usada'])} for _, row in df_itens_salvos.iterrows()]
                    
                    col_tot1, col_tot2, col_tot3, col_tot4, col_tot5 = st.columns([2.5, 2.5, 2, 1.5, 1.5])
                    with col_tot1:
                        st.info(f"💰 Total: **R$ {custo_total:.2f}**")
                    with col_tot2:
                        st.success(f"🍰 Unit: **R$ {custo_unidade:.2f}**")
                    with col_tot3:
                        st.button(
                            "📄 Duplicar", 
                            key=f"dup_rec_{dados_rec['id']}", 
                            on_click=preparar_duplicacao, 
                            args=(dados_rec['nome'], dados_rec['rendimento_unidades'], dados_rec['peso_total_g'], dados_rec.get('tempo_preparo_minutos', 60), dados_rec.get('anotacoes', ''), itens_para_editar)
                        )
                    with col_tot4:
                        st.button(
                            "✏️ Editar", 
                            key=f"edit_rec_{dados_rec['id']}", 
                            on_click=preparar_edicao, 
                            args=(dados_rec['nome'], dados_rec['rendimento_unidades'], dados_rec['peso_total_g'], dados_rec.get('tempo_preparo_minutos', 60), dados_rec.get('anotacoes', ''), itens_para_editar)
                        )
                    with col_tot5:
                        # O NOVO CADEADO DE SEGURANÇA
                        liberar_exclusao = st.checkbox("🔓 Destravar", key=f"unlock_{dados_rec['id']}")
                        if st.button("🗑️ Excluir", key=f"del_rec_{dados_rec['id']}", disabled=not liberar_exclusao, type="primary" if liberar_exclusao else "secondary"):
                            cursor = conn.cursor()
                            cursor.execute("DELETE FROM receitas WHERE id = %s", (int(dados_rec['id']),))
                            conn.commit()
                            st.rerun()
            except Exception as e:
                st.error(f"Erro ao carregar os ingredientes: {e}")
    else:
        st.info("Nenhuma ficha técnica guardada ainda.")
        
elif menu == "💲 Precificação por CMV":
    st.header("Simulador de Preço por Canal de Venda")
    receitas_df = fetch_data("SELECT * FROM receitas")
    
    if receitas_df.empty:
        st.warning("Cadastre uma receita primeiro na aba 'Fichas Técnicas'.")
    else:
        rec_sel = st.selectbox("Selecione o Doce para Precificar", receitas_df["nome"].tolist())
        rec_data = receitas_df[receitas_df["nome"] == rec_sel].iloc[0]
        
        # Cálculo dos Custos
        df_custos = fetch_data("SELECT ri.quantidade_usada, i.custo_real_unitario FROM receita_itens ri JOIN insumos i ON ri.insumo_id = i.id WHERE ri.receita_id = %s", (int(rec_data["id"]),))
        cmv_unit = (df_custos["quantidade_usada"] * df_custos["custo_real_unitario"]).sum() / float(rec_data["rendimento_unidades"])
        
        total_cf = float(fetch_data("SELECT SUM(valor_mensal) as t FROM custos_fixos").iloc[0]["t"] or 0)
        hr_mes = fetch_data("SELECT horas_trabalhadas_mes FROM config_negocio").iloc[0]["horas_trabalhadas_mes"]
        custo_min = (float(total_cf) / float(hr_mes)) / 60 if hr_mes > 0 else 0
        
        # Puxa o tempo real e anotações salvos no banco
        tempo_salvo = 60
        if "tempo_preparo_minutos" in rec_data.index and pd.notna(rec_data["tempo_preparo_minutos"]):
            tempo_salvo = int(rec_data["tempo_preparo_minutos"])
        elif "tempo_preparo" in rec_data.index and pd.notna(rec_data["tempo_preparo"]):
            tempo_salvo = int(rec_data["tempo_preparo"])
            
        anotacao_salva = rec_data["anotacoes"] if "anotacoes" in rec_data.index and pd.notna(rec_data["anotacoes"]) else ""
            
        tempo_preparo = st.number_input(
            "⏳ Tempo de preparo da receita inteira (em minutos)", 
            min_value=1, 
            value=tempo_salvo,
            key=f"tempo_cmv_unico_{rec_data['id']}"
        )
        anotacoes = st.text_area(
            "📝 Anotações e Lembretes (Opcional)", 
            value=anotacao_salva, 
            key=f"nota_cmv_unica_{rec_data['id']}"
        )
        
        # NOVO BOTÃO: Salva rapidamente sem precisar descer a página
        if st.button("💾 Salvar Tempo e Anotações"):
            try:
                cur = conn.cursor()
                cur.execute(
                    "UPDATE receitas SET tempo_preparo_minutos = %s, anotacoes = %s WHERE id = %s",
                    (tempo_preparo, anotacoes, int(rec_data["id"]))
                )
                conn.commit()
                cur.close()
                st.cache_data.clear() # Força o sistema a esquecer o cache antigo
                st.success("✅ Tempo e anotações salvos na Ficha Técnica!")
            except Exception as e:
                st.error(f"Erro ao salvar: {e}")
        
        custo_op_unit = (custo_min * tempo_preparo) / float(rec_data["rendimento_unidades"])
        custo_total = float(cmv_unit) + custo_op_unit
        
        st.markdown("### 1. Custo Real do Doce")
        col_img, col_txt = st.columns([1, 4])
        if rec_data["imagem_base64"]:
            col_img.image(base64.b64decode(rec_data["imagem_base64"]), width=120)
        col_txt.write(f"**Ingredientes (CMV):** R$ {cmv_unit:.2f}")
        col_txt.write(f"**Gastos Fixos (Rateio):** R$ {custo_op_unit:.2f}")
        col_txt.info(f"**Custo Total (Para não ter prejuízo): R$ {custo_total:.2f}**")
        
        st.markdown("---")
        st.markdown("### 2. Configure suas Taxas e Frete")
        st.write("Altere os valores livremente abaixo. Os  serão blindados na hora.")
        
        c_m, c_f = st.columns(2)
        margem = c_m.slider("Margem de Lucro Desejada (%)", min_value=0.0, max_value=100.0, value=10.0, step=1.0)
        frete_ifood = c_f.number_input("Frete Embutido (Só iFood) R$", value=3.50, step=0.50)
        
        c1, c2, c3, c4, c5 = st.columns(5)
        taxa_pix = c1.number_input("Taxa Pix (%)", value=0.50, step=0.5)
        taxa_cartao = c2.number_input("Taxa Maquininha (%)", value=5.0, step=0.5)
        taxa_vr = c3.number_input("Taxa VR/Alelo (%)", value=4.0, step=0.5)
        taxa_ifood = c4.number_input("Taxa iFood (%)", value=30.0, step=0.5)
        imposto_me = c5.number_input("Imposto ME (%)", value=4.0, step=0.5)

        st.markdown("---")
        st.markdown("### 3. Preços Mínimos Sugeridos")
        st.caption("Cobrando esses valores, sua margem de lucro em dinheiro será exatamente a mesma em qualquer canal, pois as taxas e o frete já estão cobertos.")

        # Fórmula blindada: Custo (Total + Extra) / Fator das Taxas
        def calc_preco(custo, mrg, tx, imp, custo_extra=0.0):
            fator = 1 - ((mrg + tx + imp) / 100)
            return ((custo + custo_extra) / fator) if fator > 0 else 0

        p_pix = calc_preco(custo_total, float(margem), float(taxa_pix), float(imposto_me))
        p_cartao = calc_preco(custo_total, float(margem), float(taxa_cartao), float(imposto_me))
        p_vr = calc_preco(custo_total, float(margem), float(taxa_vr), float(imposto_me))
        # O iFood recebe o custo do frete adicionado antes da multiplicação das taxas
        p_ifood = calc_preco(custo_total, float(margem), float(taxa_ifood), float(imposto_me), float(frete_ifood))
        
        res1, res2, res3, res4 = st.columns(4)
        res1.metric("💰 Pix / Dinheiro", f"R$ {p_pix:.2f}")
        res2.metric("💳 Maquininha", f"R$ {p_cartao:.2f}")
        res3.metric("🍽️ Vale Refeição", f"R$ {p_vr:.2f}")
        res4.metric("🛵 iFood (c/ frete)", f"R$ {p_ifood:.2f}")
                
        st.markdown("---")
        st.markdown("### 💾 Preços Praticados (Salvar no Sistema)")
        st.caption("Ajuste ou arredonde os valores abaixo para o preço final de venda e clique em salvar.")

        col_v1, col_v2, col_v3, col_v4 = st.columns(4)
        v_pix = col_v1.number_input("Venda Pix (R$)", value=float(p_pix), step=0.50)
        v_cartao = col_v2.number_input("Venda Maquininha (R$)", value=float(p_cartao), step=0.50)
        v_vr = col_v3.number_input("Venda VR (R$)", value=float(p_vr), step=0.50)
        v_ifood = col_v4.number_input("Venda iFood (R$)", value=float(p_ifood), step=0.50)

        if st.button("Gravar Preços Oficiais"):
            query_salvar = """
            INSERT INTO precos_praticados (produto_nome, preco_pix, preco_cartao, preco_vr, preco_ifood, custo_base, data_atualizacao)
            VALUES (%s, %s, %s, %s, %s, %s, NOW())
            ON CONFLICT (produto_nome) 
            DO UPDATE SET 
                preco_pix = EXCLUDED.preco_pix,
                preco_cartao = EXCLUDED.preco_cartao,
                preco_vr = EXCLUDED.preco_vr,
                preco_ifood = EXCLUDED.preco_ifood,
                custo_base = EXCLUDED.custo_base,
                data_atualizacao = NOW();
            """
            try:
                with conn.cursor() as cur:
                    cur.execute(query_salvar, (rec_sel, v_pix, v_cartao, v_vr, v_ifood, custo_total))
                conn.commit()
                st.success("Preços gravados com sucesso! O sistema agora monitora a margem deste produto.")
            except Exception as e:
                st.error(f"Erro ao salvar: {e}")

    st.divider()
    st.subheader("💾 Salvar Sugestão CMV")
    st.write("Guarde o valor gerado por este método para comparar na vitrine oficial.")
    
    # Campo para você digitar o valor final que a calculadora CMV de cima sugeriu (recomendo usar o valor do VR para ancorar)
    valor_cmv_salvar = st.number_input("Digite o Preço Sugerido (CMV) para salvar:", min_value=0.0, step=0.50, format="%.2f")
    
    if st.button("💾 Enviar para a Vitrine"):
        try:
            cur = conn.cursor()
            # Salva o preço, atualiza o tempo correto da receita e guarda as anotações
            cur.execute(
                "UPDATE receitas SET sugerido_cmv = %s, tempo_preparo_minutos = %s, anotacoes = %s WHERE id = %s",
                (valor_cmv_salvar, tempo_preparo, anotacoes, int(rec_data["id"]))
            )
            conn.commit()
            cur.close()
            st.success(f"✅ Sugestão de CMV, Tempo e Anotações do {rec_sel} salvos com sucesso!")
        except Exception as e:
            st.error(f"Erro ao salvar: {e}")
                
elif menu == "💸 Fluxo de Caixa":
    st.header("Registrar Entradas e Saídas")
    col1, col2 = st.columns([1, 2])
    with col1:
        with st.form("caixa"):
            tipo = st.radio("Tipo", ["Entrada", "Saída"])
            cat = st.selectbox("Categoria", ["Vendas", "Insumos", "Custos Fixos", "Taxas/Impostos", "Outros"])
            desc = st.text_input("Descrição")
            val = st.number_input("Valor (R$)", min_value=0.01)
            if st.form_submit_button("Registrar"):
                run_query("INSERT INTO fluxo_caixa (data, tipo, categoria, descricao, valor) VALUES (%s, %s, %s, %s, %s)", (datetime.today().strftime("%Y-%m-%d"), tipo, cat, desc, val))
                st.success("Registrado!")
                st.rerun()
    with col2:
        df_caixa = fetch_data("SELECT data, tipo, descricao, valor FROM fluxo_caixa ORDER BY id DESC LIMIT 15")
        st.dataframe(df_caixa)

elif menu == "📊 Ponto de Equilíbrio & DRE":
    st.header("DRE e Ponto de Equilíbrio (Break-Even)")
    
    df_dre = fetch_data("SELECT tipo, categoria, valor FROM fluxo_caixa")
    total_cf = float(fetch_data("SELECT SUM(valor_mensal) as t FROM custos_fixos").iloc[0]["t"] or 0)
    dias_trabalhados = float(fetch_data("SELECT dias_trabalhados_mes FROM config_negocio").iloc[0]["dias_trabalhados_mes"])
    
    if not df_dre.empty:
        rec_bruta = float(df_dre[df_dre['tipo'] == 'Entrada']['valor'].sum())
        custos_var = float(df_dre[(df_dre['tipo'] == 'Saída') & (df_dre['categoria'] == 'Insumos')]['valor'].sum())
        
        margem_contribuicao_pct = ((rec_bruta - custos_var) / rec_bruta) if rec_bruta > 0 else 0.30
        
        ponto_equilibrio_mensal = total_cf / margem_contribuicao_pct if margem_contribuicao_pct > 0 else 0
        ponto_equilibrio_diario = ponto_equilibrio_mensal / dias_trabalhados if dias_trabalhados > 0 else 0
        
        st.subheader("🎯 Suas Metas de Sobrevivência")
        col1, col2 = st.columns(2)
        col1.metric("Meta de Faturamento MENSAL", f"R$ {ponto_equilibrio_mensal:.2f}", help="Tudo o que vender acima disso é lucro real.")
        col2.metric(f"Meta DIÁRIA ({dias_trabalhados} dias/mês)", f"R$ {ponto_equilibrio_diario:.2f}")
        
        st.markdown("---")
        st.subheader("Resumo do Mês (DRE)")
        lucro = rec_bruta - float(df_dre[df_dre['tipo'] == 'Saída']['valor'].sum())
        st.write(f"**Receita Bruta:** R$ {rec_bruta:.2f}")
        st.write(f"**Lucro Líquido Atual:** R$ {lucro:.2f}")
    else:
        st.warning("Registre movimentações no Fluxo de Caixa para ver sua DRE e Ponto de Equilíbrio.")

if menu == "🛒 Estoque & Compras":
    st.header("Controle de Estoque e Lista de Compras")
    
    # Função segura e isolada para esta aba, evitando conflitos de conexão
    def carregar_estoque_seguro():
        try:
            cursor = conn.cursor()
            # Garante que a coluna existe
            cursor.execute("ALTER TABLE insumos ADD COLUMN IF NOT EXISTS estoque_minimo NUMERIC DEFAULT 0;")
            conn.commit()
            
            # Puxa os dados diretamente para um DataFrame
            query = "SELECT id, nome, marca, unidade, estoque_atual, estoque_minimo FROM insumos ORDER BY nome"
            df = pd.read_sql(query, conn)
            return df
        except Exception as e:
            try:
                conn.rollback()
            except:
                pass
            return pd.DataFrame()

    df_estoque = carregar_estoque_seguro()

    if df_estoque.empty:
        st.info("Nenhum insumo cadastrado ainda ou tabela vazia. Vá à aba de Insumos para cadastrar o primeiro item!")
    else:
        st.subheader("📦 Atualização Rápida de Estoque")
        st.write("Edite as quantidades diretamente na tabela abaixo e clique em Salvar!")
        
        # Tabela interativa para edição rápida
        df_editado = st.data_editor(
            df_estoque,
            column_config={
                "id": None, # Esconde a coluna ID
                "nome": st.column_config.TextColumn("Insumo", disabled=True),
                "marca": st.column_config.TextColumn("Marca", disabled=True),
                "unidade": st.column_config.TextColumn("Unid.", disabled=True),
                "estoque_atual": st.column_config.NumberColumn("Estoque Atual", min_value=0.0, format="%.2f"),
                "estoque_minimo": st.column_config.NumberColumn("Estoque Mínimo (Alerta)", min_value=0.0, format="%.2f")
            },
            hide_index=True,
            use_container_width=True
        )
        
        if st.button("💾 Salvar Estoque Atualizado"):
            try:
                cursor = conn.cursor()
                for index, row in df_editado.iterrows():
                    cursor.execute(
                        "UPDATE insumos SET estoque_atual=%s, estoque_minimo=%s WHERE id=%s", 
                        (row['estoque_atual'], row['estoque_minimo'], row['id'])
                    )
                conn.commit()
                st.success("Tudo atualizado! Suas quantidades foram salvas.")
                st.rerun()
            except Exception as ex:
                try:
                    conn.rollback()
                except:
                    pass
                st.error(f"Erro ao salvar: {ex}")
            
        st.markdown("---")
        st.subheader("🛒 Sua Lista de Compras")
        
        # Filtra automaticamente quem está com o estoque abaixo ou abaixo/igual ao mínimo
        df_compras = df_editado[df_editado['estoque_atual'] <= df_editado['estoque_minimo']]
        
        if df_compras.empty:
            st.success("🎉 Tudo em dia! Você não tem nenhum item abaixo do estoque mínimo.")
        else:
            st.warning(f"Atenção: Você tem {len(df_compras)} itens precisando de reposição!")
            st.dataframe(
            df_compras[['nome', 'marca', 'estoque_atual', 'estoque_minimo', 'unidade']],
            hide_index=True,
            use_container_width=True)

elif menu == "📋 Preços Oficiais":
    st.header("📋 Vitrine de Preços e Margens")
    st.caption("Painel gerencial para comparar o seu custo real, as sugestões matemáticas (Markup e CMV) e o preço final oficial.")

    query_precos = """
    SELECT nome as "Doce", 
           custo_total as "Custo Total (R$)",
           sugerido_markup as "Sugerido Markup (R$)",
           sugerido_cmv as "Sugerido CMV (R$)",
           preco_particular as "Oficial Particular (R$)", 
           preco_ifood as "Oficial iFood (R$)" 
    FROM receitas 
    WHERE preco_particular > 0 OR preco_ifood > 0 OR sugerido_cmv > 0 OR sugerido_markup > 0
    ORDER BY nome ASC
    """
    df_precos = fetch_data(query_precos)

    if df_precos.empty:
        st.info("Nenhum preço oficial foi salvo ainda. Calcule um doce e clique em Salvar!")
    else:
        st.dataframe(
            df_precos,
            column_config={
                "Custo Total (R$)": st.column_config.NumberColumn("📦 Custo", format="R$ %.2f"),
                "Sugerido Markup (R$)": st.column_config.NumberColumn("🎯 Sug. Markup", format="R$ %.2f"),
                "Sugerido CMV (R$)": st.column_config.NumberColumn("📊 Sug. CMV", format="R$ %.2f"),
                "Oficial Particular (R$)": st.column_config.NumberColumn("🛍️ Oficial Particular", format="R$ %.2f"),
                "Oficial iFood (R$)": st.column_config.NumberColumn("🛵 Oficial iFood", format="R$ %.2f")
            },
            hide_index=True,
            use_container_width=True
        )

elif menu == "🛒 Estoque & Compras":
    st.header("🛒 Controle de Estoque & Compras")
    df_compras = fetch_data("SELECT nome, marca, estoque_atual, estoque_minimo, unidade FROM insumos WHERE estoque_atual <= estoque_minimo ORDER BY nome ASC")
    
    if df_compras.empty:
        st.success("Tudo certo! Nenhum insumo abaixo do estoque mínimo.")
    else:
        st.warning(f"Atenção: Você tem {len(df_compras)} itens precisando de reposição!")
        st.dataframe(
            df_compras[['nome', 'marca', 'estoque_atual', 'estoque_minimo', 'unidade']],
            hide_index=True,
            use_container_width=True
        )

elif menu == "📈 Precificação por Markup":
    st.header("📈 Precificação Inteligente (Método Planilha)")
    st.caption("Calcula o preço perfeito cruzando os custos da receita com a sua meta de vendas e lucro.")

    df_receitas = fetch_data("SELECT id, nome, rendimento_unidades, anotacoes FROM receitas ORDER BY nome ASC")
    
    if df_receitas.empty:
        st.warning("Nenhuma ficha técnica encontrada. Vá à aba 'Fichas Técnicas' para criar uma.")
    else:
        produto_sel = st.selectbox("Selecione o Doce para precificar:", df_receitas['nome'].tolist())
        rec_data = df_receitas[df_receitas['nome'] == produto_sel].iloc[0]
        rendimento = float(rec_data["rendimento_unidades"])
        
        anotacao_salva = rec_data["anotacoes"] if pd.notna(rec_data["anotacoes"]) else ""
        
        st.markdown(f"### 🧁 {produto_sel} (Rende {int(rendimento)} unidades)")
        anotacoes = st.text_area("📝 Anotações e Lembretes (Opcional)", value=anotacao_salva, key=f"nota_mkp_{rec_data['id']}")
        
        query_custos = """
        SELECT i.nome as "Insumo", ri.quantidade_usada as "Qtd", 
               i.unidade as "Unid", (ri.quantidade_usada * i.custo_real_unitario) as "Custo Parcial"
        FROM receita_itens ri 
        JOIN insumos i ON ri.insumo_id = i.id 
        WHERE ri.receita_id = %s
        """
        df_custos_detalhe = fetch_data(query_custos, (int(rec_data["id"]),))
        
        with st.expander("👀 1. Separar Ingredientes de Embalagens (Clique aqui)", expanded=True):
            st.caption("Marque a caixinha nas embalagens. O sistema vai descontá-las do custo da receita automaticamente!")
            if not df_custos_detalhe.empty:
                df_custos_detalhe["É Embalagem?"] = False
                df_custos_detalhe = df_custos_detalhe[["É Embalagem?", "Insumo", "Qtd", "Unid", "Custo Parcial"]]
                
                df_editado = st.data_editor(
                    df_custos_detalhe,
                    column_config={
                        "É Embalagem?": st.column_config.CheckboxColumn("É Embalagem?", default=False),
                        "Custo Parcial": st.column_config.NumberColumn("Custo Total na Receita", format="R$ %.2f")
                    },
                    disabled=["Insumo", "Qtd", "Unid", "Custo Parcial"],
                    hide_index=True, use_container_width=True
                )
                
                soma_embalagens = df_editado[df_editado["É Embalagem?"] == True]["Custo Parcial"].sum()
                soma_ingredientes = df_editado[df_editado["É Embalagem?"] == False]["Custo Parcial"].sum()
                
                emb_unit = soma_embalagens / rendimento if rendimento > 0 else 0
                ing_unit = soma_ingredientes / rendimento if rendimento > 0 else 0
            else:
                st.info("Nenhum ingrediente cadastrado.")
                emb_unit = 0.0
                ing_unit = 0.0

        st.divider()
        
        st.subheader("📝 2. Custos Unitários Base (Preenchimento Livre)")
        st.info("Estes campos já vêm com a conta dividida da tabela acima, mas estão destravados! Você tem total liberdade para apagar e digitar o valor que quiser.")
        
        c1, c2 = st.columns(2)
        with c1:
            custo_base_livre = st.number_input("Custo APENAS dos Ingredientes (R$)", value=float(ing_unit), step=0.10)
        with c2:
            custo_embalagem_livre = st.number_input("Custo APENAS da Embalagem (R$)", value=float(emb_unit), step=0.10)
            
        st.divider()

        st.subheader("🎯 3. A sua Meta de Negócio (A Mágica da Planilha)")
        try:
            total_cf_df = fetch_data("SELECT SUM(valor_mensal) as t FROM custos_fixos")
            total_cf = float(total_cf_df.iloc[0]["t"]) if not total_cf_df.empty and pd.notna(total_cf_df.iloc[0]["t"]) else 0.0
        except:
            total_cf = 0.0

        col_m1, col_m2, col_m3 = st.columns(3)
        with col_m1:
            fat_estimado = st.number_input("Faturamento Mensal Estimado (R$)", value=21000.0, step=500.0)
        with col_m2:
            lucro_desejado = st.number_input("Lucro Líquido Desejado (%)", value=10.0, step=1.0)
        with col_m3:
            st.info(f"**Custos Fixos Atuais:**\n R$ {total_cf:.2f}")

        perc_cf = (total_cf / fat_estimado * 100) if fat_estimado > 0 else 0
        margem_necessaria = perc_cf + lucro_desejado
        st.caption(f"📊 *Para faturar R$ {fat_estimado:.2f}, os seus Custos Fixos pesam **{perc_cf:.1f}%**. Somando com o lucro de **{lucro_desejado:.1f}%**, o sistema blindou **{margem_necessaria:.1f}%** de cada venda.*")

        st.divider()
        
        st.subheader("🛵 4. Frete e Taxas dos Canais de Venda")
        frete_ifood = st.number_input("Frete Embutido (Só iFood) R$", value=3.50, step=0.50)
        
        imposto_me = 4.0
        c_p, c_m, c_v, c_i = st.columns(4)
        t_pix = c_p.number_input("Taxa Pix (%)", value=0.50)
        t_maq = c_m.number_input("Taxa Maq (%)", value=5.0)
        t_vr = c_v.number_input("Taxa VR (%)", value=4.0)
        t_ifood = c_i.number_input("Taxa iFood (%)", value=30.0)
        
        st.subheader("💰 5. Preços Sugeridos e Lucro em Reais")
        
        def calc_preco_blindado(taxa_canal, custo_ing, custo_emb):
            fator_ing = 1 - (perc_cf + lucro_desejado + imposto_me + taxa_canal) / 100
            fator_emb = 1 - (imposto_me + taxa_canal) / 100
            
            if fator_ing <= 0 or fator_emb <= 0:
                return 0.0, 0.0, 0.0
                
            p_ing = custo_ing / fator_ing
            p_emb = custo_emb / fator_emb
            return p_ing + p_emb, p_ing, p_emb

        p_pix, p_ing_pix, p_emb_pix = calc_preco_blindado(t_pix, custo_base_livre, custo_embalagem_livre)
        p_maq, p_ing_maq, p_emb_maq = calc_preco_blindado(t_maq, custo_base_livre, custo_embalagem_livre)
        p_vr, p_ing_vr, p_emb_vr = calc_preco_blindado(t_vr, custo_base_livre, custo_embalagem_livre)
        
        taxas_ifood_total = (t_ifood + imposto_me) / 100
        liquido_maq = p_maq * (1 - (t_maq + imposto_me) / 100)
        p_ifood = (liquido_maq + frete_ifood) / (1 - taxas_ifood_total) if taxas_ifood_total < 1 else 0.0
        
        custo_direto = custo_base_livre + custo_embalagem_livre
        def get_m(preco):
            return preco / custo_direto if custo_direto > 0 else 0.0
            
        col_p1, col_p2, col_p3, col_p4 = st.columns(4)
        with col_p1:
            st.metric("💰 Pix / Dinheiro", f"R$ {p_pix:.2f}", f"Markup: {get_m(p_pix):.2f}x", delta_color="off")
            st.success(f"Lucro Limpo: R$ {p_ing_pix * (lucro_desejado/100):.2f}")
        with col_p2:
            st.metric("💳 Maquininha", f"R$ {p_maq:.2f}", f"Markup: {get_m(p_maq):.2f}x", delta_color="off")
            st.success(f"Lucro Limpo: R$ {p_ing_maq * (lucro_desejado/100):.2f}")
        with col_p3:
            st.metric("🎟️ VR", f"R$ {p_vr:.2f}", f"Markup: {get_m(p_vr):.2f}x", delta_color="off")
            st.success(f"Lucro Limpo: R$ {p_ing_vr * (lucro_desejado/100):.2f}")
        with col_p4:
            st.metric("🛵 iFood (c/ frete)", f"R$ {p_ifood:.2f}", f"Markup: {get_m(p_ifood):.2f}x", delta_color="off")
            st.success(f"Lucro Limpo: R$ {p_ing_maq * (lucro_desejado/100):.2f}")

        st.markdown("---")
        st.markdown("##### 🔗 Opção Parcelada — Link InfinitePay Crédito 3x")
        col_3x_1, col_3x_2, col_3x_3 = st.columns([1, 1.2, 1.2])
        with col_3x_1:
            t_3x = st.number_input("Taxa Link 3x (%)", value=7.01, step=0.01, format="%.2f")
        p_3x, p_ing_3x, p_emb_3x = calc_preco_blindado(t_3x, custo_base_livre, custo_embalagem_livre)
        parcela_3x = p_3x / 3 if p_3x > 0 else 0.0
        with col_3x_2:
            st.metric("💳 Link Crédito 3x (Total)", f"R$ {p_3x:.2f}", f"3x de R$ {parcela_3x:.2f} | Markup: {get_m(p_3x):.2f}x", delta_color="off")
        with col_3x_3:
            st.success(f"Lucro Limpo (3x): R$ {p_ing_3x * (lucro_desejado/100):.2f}")
            st.caption(f"Acréscimo vs. Maquininha: +R$ {(p_3x - p_maq):.2f}")

        st.markdown("---")
        if p_ing_pix > 0 and perc_cf > 0:
            margem_reais_cf = p_ing_pix * (perc_cf / 100)
            if margem_reais_cf > 0:
                unidades_be = total_cf / margem_reais_cf
                st.info(f"🎯 **Ponto de Equilíbrio:** Se vender apenas {produto_sel}, precisará vender **{int(unidades_be)} unidades** por mês no Pix para pagar o Custo Fixo do ateliê. Acima disso, é lucro limpo!")

        st.divider()
        
        st.subheader("💾 6. Salvar Preços de Venda")
        st.write("Defina o valor final arredondado que você vai cobrar do cliente. Escolha abaixo se quer ancorar o Particular na Maquininha (à vista) ou no Link 3x.")
        
        base_particular = st.radio(
            "Base de sugestão para o Preço Particular:",
            ["💳 Maquininha (à vista)", "🔗 Link Crédito 3x (InfinitePay)"],
            horizontal=True
        )
        sugestao_part = p_3x if "3x" in base_particular else p_maq
        
        col_s1, col_s2 = st.columns(2)
        with col_s1:
            preco_def_part = st.number_input(
                "Preço Final - Particular (WhatsApp/Retirada)",
                value=float(sugestao_part),
                step=0.50,
                format="%.2f",
                key=f"preco_part_{produto_sel}_{base_particular}_{sugestao_part:.2f}"
            )
        with col_s2:
            preco_def_ifood = st.number_input(
                "Preço Final - iFood",
                value=float(p_ifood),
                step=0.50,
                format="%.2f",
                key=f"preco_ifood_{produto_sel}_{p_ifood:.2f}"
            )
            
        if st.button("💾 Salvar Preços Oficiais", type="primary"):
            try:
                custo_final_produto = custo_base_livre + custo_embalagem_livre
                run_query(
                    "UPDATE receitas SET preco_particular = %s, preco_ifood = %s, custo_total = %s, sugerido_markup = %s, anotacoes = %s WHERE id = %s",
                    (preco_def_part, preco_def_ifood, custo_final_produto, sugestao_part, anotacoes, int(rec_data["id"]))
                )
                st.success(f"✅ Sucesso! Os preços do {produto_sel} foram salvos no banco de dados (base: {base_particular}).")
                st.info("💡 Vá até a aba 'Preços Oficiais' para visualizar a sua tabela completa!")
            except Exception as e:
                st.error(f"Erro ao salvar: {e}")
