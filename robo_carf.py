import requests
import json
import sqlite3
import pandas as pd
import smtplib
import xlsxwriter
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import os
import logging
from datetime import datetime
import re
import time  # Adicionando import do módulo time
import html
import unicodedata

# Suprimir avisos de requisição insegura (quando verify=False)
requests.packages.urllib3.disable_warnings(requests.packages.urllib3.exceptions.InsecureRequestWarning)

# --- Configurações ---
# Corrigido: Adicionado '&rows=100000&wt=json' para solicitar JSON e muitos resultados
CARF_API_URL = "https://acordaos.economia.gov.br/solr/acordaos2_shard13_replica_n75/browse?&q=&fq=ano_publicacao_s:%222025%22&rows=100000&wt=json"
DB_NAME = "carf_decisoes.db"
TABLE_NAME = "decisoes"
INSERT_TIMESTAMP_COLUMN = "inserido_em"

# Palavras-chave para busca
KEYWORDS_IRPJ_CSLL = ["IRPJ", "CSLL", "Imposto de Renda", "Imposto Sobre a Renda", "Contribuição Social Sobre o Lucro Líquido"]
KEYWORDS_LEI_BEM = ["Lei do Bem", "Inovação Tecnológica", "Lei nº 11.196", "Lei nº. 11.196", "P&D", "PD&I", "Pesquisa e desenvolvimento"]
PROHIBITED_DILIGENCIA_TERMS = [
    "converta o julgamento em diligência",
    "converter o julgamento em diligência",
    "Conversão do Julgamento em Diligência",
]

# Colunas de interesse do JSON e para o Banco de Dados/Excel
COLUMNS_TO_STORE = [
    "numero_decisao_s", # Usada como chave primária
    "dt_index_tdt",
    "camara_s",
    "ementa_s",
    "turma_s", # Corrigido de 'turmas' para 'turma_s' conforme JSON
    "dt_publicacao_tdt",
    "numero_processo_s",
    "conteudo_id_s",
    "nome_arquivo_pdf_s",
    "secao_s",
    "conteudo_txt" # Será tratado (join)
]

# Colunas que search_decisions deve preparar (base para o Excel)
# LINK, ACÓRDÃO, RELATÓRIO, VOTO, CONCLUSÃO são adicionados/formatados depois.
# dt_index_tdt foi removido conforme nova especificação de colunas do Excel.
COLUMNS_FOR_EXCEL = [
    "matching_keyword",
    "dt_publicacao_tdt",
    "numero_processo_s",
    "numero_decisao_s",
    "conteudo_id_s",
    "nome_arquivo_pdf_s",
    "camara_s",
    "ementa_s",
    "turma_s",
    "secao_s",
    "conteudo_txt"
]

# Ordem final das colunas no arquivo Excel
FINAL_EXCEL_COLUMN_ORDER = [
    "LINK",
    "matching_keyword",
    "dt_publicacao_tdt",
    "numero_processo_s",
    "numero_decisao_s",
    "conteudo_id_s",
    "nome_arquivo_pdf_s",
    "camara_s",
    "ementa_s",
    "turma_s",
    "secao_s",
    "ACÓRDÃO",
    "RELATÓRIO",
    "VOTO",
    "CONCLUSÃO",
    "conteudo_txt"
]


# Configurações de Email (Use Senha de App se tiver 2FA)
EMAIL_SENDER = "decisoes.carf@gmail.com"
EMAIL_PASSWORD = "zxem ytya zkva oqcs" # Considere usar variáveis de ambiente ou um método mais seguro
EMAIL_RECEIVERS = [
    "oguizilini@sterlingcorp.com.br",
    # "DIRETOS@sterlingcorp.com.br",

    # Adicione mais emails aqui, um por linha
]
EMAIL_SUBJECT = f"Novas Decisões CARF Encontradas - {datetime.now().strftime('%d/%m/%Y')}"

# Configuração de Logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# --- Funções Auxiliares ---

def setup_database():
    """Cria o banco de dados, garante a tabela e coluna de timestamp."""
    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()

        data_columns_sql = ", ".join(
            [f'"{col}" TEXT COLLATE NOCASE' for col in COLUMNS_TO_STORE if col != "numero_decisao_s"]
        )
        create_table_sql = f"""
        CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
            "numero_decisao_s" TEXT PRIMARY KEY,
            {data_columns_sql},
            "{INSERT_TIMESTAMP_COLUMN}" TEXT
        );
        """
        cursor.execute(create_table_sql)

        cursor.execute(f"PRAGMA table_info({TABLE_NAME})")
        existing_columns = {row[1] for row in cursor.fetchall()}
        if INSERT_TIMESTAMP_COLUMN not in existing_columns:
            cursor.execute(
                f'ALTER TABLE {TABLE_NAME} ADD COLUMN "{INSERT_TIMESTAMP_COLUMN}" TEXT'
            )

        conn.commit()
        logging.info(f"Banco de dados '{DB_NAME}' e tabela '{TABLE_NAME}' verificados/criados.")
    except sqlite3.Error as e:
        logging.error(f"Erro ao configurar o banco de dados: {e}")
        raise
    finally:
        if conn:
            conn.close()

def get_database_count():
    """Retorna o número de registros na tabela de decisões."""
    count = 0
    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        cursor.execute(f"SELECT COUNT(*) FROM {TABLE_NAME}")
        count = cursor.fetchone()[0]
        logging.info(f"Número de decisões no banco de dados: {count}")
    except sqlite3.Error as e:
        logging.error(f"Erro ao contar registros no banco de dados: {e}")
    finally:
        if conn:
            conn.close()
    return count

def fetch_carf_data(url):
    """Busca os dados JSON da API do CARF, tentando até 2 vezes em caso de erro."""
    for attempt in range(2):
        try:
            logging.info(f"Buscando dados da URL: {url} (tentativa {attempt + 1}/2)")
            response = requests.get(url, timeout=120, verify=False)
            response.raise_for_status()
            logging.debug(f"Conteúdo da resposta recebida:\n{response.text}")
            data = response.json()
            logging.info("Dados JSON obtidos com sucesso.")
            return data
        except requests.exceptions.RequestException as e:
            logging.error(f"Erro ao buscar dados da API do CARF (tentativa {attempt + 1}/2): {e}")
        except json.JSONDecodeError as e:
            logging.error(f"Erro ao decodificar JSON da resposta (tentativa {attempt + 1}/2): {e}")
            if 'response' in locals():
                logging.error(f"Status code: {response.status_code}")
                logging.error(f"Primeiros 500 caracteres da resposta: {response.text[:500]}")
        if attempt == 0:
            logging.info("Tentando novamente em 5 segundos...")
            time.sleep(5)
    return None

def process_and_store_decisions(json_data):
    """
    Processa os dados do JSON, insere novas decisões no DB
    e retorna a lista de números das novas decisões inseridas.
    """
    if not json_data or 'response' not in json_data or 'docs' not in json_data['response']:
        logging.warning("Dados JSON inválidos ou vazios recebidos.")
        return []

    decisions = json_data['response']['docs']
    new_decision_ids = []
    conn = None
    inserted_count = 0

    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()

        run_timestamp = datetime.now().isoformat(sep=' ', timespec='microseconds')
        placeholders = ", ".join(["?"] * (len(COLUMNS_TO_STORE) + 1))
        insert_columns = [f'"{col}"' for col in COLUMNS_TO_STORE] + [f'"{INSERT_TIMESTAMP_COLUMN}"']
        cols_for_insert = ', '.join(insert_columns)
        sql_insert = f"INSERT OR IGNORE INTO {TABLE_NAME} ({cols_for_insert}) VALUES ({placeholders})"
        # OR IGNORE faz com que o SQLite ignore a inserção se a chave primária já existir

        for decision in decisions:
            numero_decisao = decision.get("numero_decisao_s")
            if not numero_decisao:
                logging.warning(f"Decisão sem 'numero_decisao_s' encontrada, pulando: {decision.get('id', 'ID não disponível')}")
                continue

            # Prepara os dados para inserção, tratando valores ausentes e listas
            data_to_insert = []
            for col in COLUMNS_TO_STORE:
                value = decision.get(col)
                if col == "conteudo_txt":
                    if isinstance(value, list):
                        value = "\n".join(value)
                    if isinstance(value, str):
                        # Primeiro, pega só o que vem após "| Conteúdo =>"
                        if "| Conteúdo =>" in value:
                            value = value.split("| Conteúdo =>", 1)[1].strip()
                        # Remove o padrão "DOCUMENTO VALIDADO" com quebras de linha entre letras
                        value = re.sub(
                            r'(Metadados[\s\S]*?\n(?=ASSUNTO|Assunto)|D[  \n]*O[  \n]*C[  \n]*U[  \n]*M[  \n]*E[  \n]*N[  \n]*T[  \n]*O[  \n]*V[  \n]*A[  \n]*L[  \n]*I[  \n]*D[  \n]*A[  \n]*D[  \n]*O[  \n]*|R[  \n]*E[  \n]*S[  \n]*O[  \n]*L[  \n]*U[  \n]*Ç[  \n]*Ã[  \n]*O[  \n]*G[  \n]*E[  \n]*R[  \n]*A[  \n]*D[  \n]*A[  \n]*N[  \n]*O[  \n]*P[  \n]*G[  \n]*D[  \n]*\-[  \n]*C[  \n]*A[  \n]*R[  \n]*F[  \n]*P[  \n]*R[  \n]*O[  \n]*C[  \n]*E[  \n]*S[  \n]*S[  \n]*O[  \n]*|M[  \n]*I[  \n]*N[  \n]*U[  \n]*T[  \n]*A[  \n]*P[  \n]*R[  \n]*É[  \n]*\-[  \n]*V[  \n]*A[  \n]*L[  \n]*I[  \n]*D[  \n]*A[  \n]*D[  \n]*A)',
                            '\n', value, flags=re.IGNORECASE
                        )
                        # Remove quebras de linha e espaços em excesso
                        value = re.sub(r'\s*\n\s*', '\n', value)  # Remove espaços antes/depois de \n
                        value = re.sub(r'\n{2,}', '\n\n', value)  # Reduz múltiplas quebras de linha para no máximo duas
                        value = re.sub(r'[ \t]+', ' ', value)     # Reduz múltiplos espaços/tabs para um espaço
                        value = value.strip()
                elif value is None:
                    value = "" # Armazena string vazia para campos nulos
                data_to_insert.append(str(value)) # Garante que tudo seja string

            data_to_insert.append(run_timestamp)

            try:
                cursor.execute(sql_insert, tuple(data_to_insert))
                if cursor.rowcount > 0: # Verifica se a inserção ocorreu (rowcount > 0)
                    new_decision_ids.append(numero_decisao)
                    inserted_count += 1
            except sqlite3.Error as e:
                 # Log específico para erro de inserção, mas continua o loop
                 logging.error(f"Erro ao inserir decisão {numero_decisao}: {e}. Dados: {data_to_insert}")


        conn.commit()
        logging.info(f"{inserted_count} novas decisões inseridas no banco de dados.")

    except sqlite3.Error as e:
        logging.error(f"Erro durante o processamento/armazenamento no banco de dados: {e}")
        if conn:
            conn.rollback() # Desfaz alterações em caso de erro geral
    finally:
        if conn:
            conn.close()

    return new_decision_ids

def search_decisions(keywords, decision_ids=None):
    """
    Busca decisões no banco de dados que contenham as palavras-chave na ementa ou decisão.
    Se decision_ids for fornecido, busca apenas dentro dessas decisões.
    Retorna um DataFrame do pandas com os resultados, incluindo 'numero_decisao_s' e 'matching_keyword'.
    """
    # COLUMNS_FOR_EXCEL agora inclui "numero_decisao_s" e "matching_keyword"
    # Colunas a serem efetivamente selecionadas do banco de dados (todas de COLUMNS_FOR_EXCEL exceto a nova 'matching_keyword')
    db_select_columns = [col for col in COLUMNS_FOR_EXCEL if col != "matching_keyword"]

    # DataFrame para armazenar resultados finais, inicializado com todas as colunas esperadas
    final_df_columns = COLUMNS_FOR_EXCEL # Esta é a lista global já atualizada
    results_df = pd.DataFrame(columns=final_df_columns) # Inicializa vazio com todas as colunas finais
    conn = None

    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()

        keyword_conditions = []
        for keyword_param in keywords: # 'keywords' é o parâmetro da função
            # Busca case-insensitive nas colunas de texto (COLLATE NOCASE na tabela deve cuidar disso para LIKE)
            keyword_conditions.append(f'("ementa_s" LIKE ? OR "conteudo_txt" LIKE ?)')
        keyword_where_clause = " OR ".join(keyword_conditions)

        params_for_like = []
        for keyword_param in keywords:
            params_for_like.extend([f'%{keyword_param}%', f'%{keyword_param}%'])
        
        current_params = list(params_for_like) # Copia para poder adicionar mais params

        # Monta a query para selecionar as colunas do DB
        cols_for_sql_select = ', '.join([f'"{col}"' for col in db_select_columns])
        # A cláusula NOT para IRPF deve ser case-insensitive também (COLLATE NOCASE deve ajudar)
        query = f'SELECT {cols_for_sql_select} FROM {TABLE_NAME} WHERE ({keyword_where_clause}) AND NOT ("ementa_s" LIKE "%IRPF%" OR "ementa_s" LIKE "%Imposto de Renda Sobre a Pessoa Física%" OR "ementa_s" LIKE "%Imposto Sobre a Renda de Pessoa Física%")'

        if PROHIBITED_DILIGENCIA_TERMS:
            prohibited_clauses = []
            for _ in PROHIBITED_DILIGENCIA_TERMS:
                prohibited_clauses.append('("ementa_s" LIKE ? OR "conteudo_txt" LIKE ?)')
            query += f' AND NOT ({" OR ".join(prohibited_clauses)})'
            for term in PROHIBITED_DILIGENCIA_TERMS:
                pattern = f'%{term}%'
                current_params.extend([pattern, pattern])

        if decision_ids and len(decision_ids) > 0:
            placeholders_for_ids = ', '.join(['?'] * len(decision_ids))
            query += f' AND "numero_decisao_s" IN ({placeholders_for_ids})'
            current_params.extend(decision_ids)
        
        logging.debug(f"Executando query em search_decisions: {query} com params: {str(current_params)[:500]}...") # Log params truncado
        cursor.execute(query, tuple(current_params))
        db_query_results = cursor.fetchall()

        if db_query_results:
            # DataFrame temporário com os dados do banco
            temp_df_from_db = pd.DataFrame(db_query_results, columns=db_select_columns)

            # Filtro reforçado (accent-insensitive) por termos proibidos usando ementa + conteúdo completo
            normalized_forbidden = [normalize_text_for_match(t) for t in PROHIBITED_DILIGENCIA_TERMS]
            cols_to_check = [c for c in ["ementa_s", "conteudo_txt"] if c in temp_df_from_db.columns]

            def row_has_forbidden(row) -> bool:
                combined = " ".join(str(row.get(c, "") or "") for c in cols_to_check)
                norm = normalize_text_for_match(combined)
                return any(term in norm for term in normalized_forbidden)

            before_count = len(temp_df_from_db)
            temp_df_from_db = temp_df_from_db[~temp_df_from_db.apply(row_has_forbidden, axis=1)].reset_index(drop=True)
            removed = before_count - len(temp_df_from_db)
            if removed > 0:
                logging.info(f"Filtro de diligência removeu {removed} decisão(ões) por conter termo proibido.")

            # Cálculo de matching keywords após o filtro
            matched_keywords_for_each_row = []
            for _, row_data in temp_df_from_db.iterrows():
                text_to_search_in = (str(row_data.get('ementa_s', '')) + " " + str(row_data.get('conteudo_txt', '')))
                norm_text = normalize_text_for_match(text_to_search_in)

                current_row_found_keywords = []
                for kw_to_check in keywords:
                    if normalize_text_for_match(kw_to_check) in norm_text:
                        current_row_found_keywords.append(kw_to_check)

                matched_keywords_for_each_row.append(", ".join(sorted(set(current_row_found_keywords))))

            temp_df_from_db['matching_keyword'] = matched_keywords_for_each_row

            # Garante a ordem correta das colunas conforme COLUMNS_FOR_EXCEL e que todas estejam presentes
            results_df = temp_df_from_db.reindex(columns=final_df_columns)

            # A remoção de duplicatas baseada em 'numero_decisao_s' é feita no bloco principal após concatenar os DataFrames.
            # Se precisar remover duplicatas aqui também (antes da concatenação), pode ser feito:
            # if 'numero_decisao_s' in results_df.columns:
            #     results_df = results_df.drop_duplicates(subset=['numero_decisao_s'], keep='first')
            
            logging.info(f"{len(results_df)} decisões processadas para as palavras-chave: {', '.join(keywords)}")
        else:
            logging.info(f"Nenhuma decisão encontrada no DB para as palavras-chave: {', '.join(keywords)}")

    except sqlite3.Error as e:
        logging.error(f"Erro SQLite em search_decisions: {e}. Query: {query if 'query' in locals() else 'Não definida'}")
    except Exception as e:
        logging.error(f"Erro inesperado em search_decisions: {e}")
    finally:
        if conn:
            conn.close()
            
    return results_df

def extrair_partes_conteudo_txt(conteudo):
    partes = {
        "ACÓRDÃO": "",
        "RELATÓRIO": "",
        "VOTO": "",
        "CONCLUSÃO": ""
    }
    if not isinstance(conteudo, str):
        return partes

    # ACÓRDÃO
    match = re.search(r'(ACÓRDÃO[ ]*\n[\S\s]*?\n)(?=\n*[ ]*RELATÓRIO)', conteudo,  re.MULTILINE)
    if match:
        partes["ACÓRDÃO"] = match.group(1).strip()

    # RELATÓRIO
    match = re.search(r'(RELATÓRIO[\S\s]*?\n)(?=\n*VOTO)', conteudo, re.MULTILINE)
    if match:
        partes["RELATÓRIO"] = match.group(1).strip()

    # VOTO
    match = re.search(r'(VOTO[\S\s]*?)(?=\n*[ ]*CONCLUSÃO|\n*[ ]*^Portanto|\n*.*?(?:[Dd]ocumento)?[ ]*[Aa]ssinado[ ]*[Dd]igitalmente)', conteudo, re.MULTILINE)
    if match:
        partes["VOTO"] = match.group(1).strip()

    # CONCLUSÃO
    match = re.search(r'((?:CONCLUSÃO|^[ ]*Portanto)[\S\s]*?\n)(?=\n*.*?(?:[Dd]ocumento)?[ ]*[Aa]ssinado[ ]*[Dd]igitalmente)', conteudo, re.MULTILINE)
    if match:
        partes["CONCLUSÃO"] = match.group(1).strip()

    return partes

def create_excel_report(df, filename):
    """Cria um arquivo Excel a partir de um DataFrame, com colunas na ordem especificada e links clicáveis."""
    if df.empty:
        logging.info(f"DataFrame vazio, nenhum arquivo Excel será criado para '{filename}'.")
        return False
    try:
        # Garante que o diretório exista (se o filename incluir um path)
        output_dir = os.path.dirname(filename)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir)

        df_for_excel = df.copy() # Trabalhar com uma cópia para evitar modificar o DataFrame original

        # Garantir que a coluna LINK exista se conteudo_id_s estiver presente
        if 'conteudo_id_s' in df_for_excel.columns and 'LINK' not in df_for_excel.columns:
            df_for_excel['LINK'] = "https://carf.fazenda.gov.br/sincon/public/pages/ConsultarJurisprudencia/listaJurisprudencia.jsf?idAcordao=" + df_for_excel['conteudo_id_s'].astype(str)
        elif 'LINK' not in df_for_excel.columns: # Se não tem como criar LINK, adiciona uma coluna vazia para manter a ordem
            df_for_excel['LINK'] = ""

        # Adiciona as colunas derivadas por regex (ACÓRDÃO, RELATÓRIO, VOTO, CONCLUSÃO)
        # Estas são adicionadas independentemente do nome do arquivo, se 'conteudo_txt' existir.
        if "conteudo_txt" in df_for_excel.columns:
            partes_extraidas_list = df_for_excel["conteudo_txt"].apply(extrair_partes_conteudo_txt).tolist()
            partes_df = pd.DataFrame(partes_extraidas_list, index=df_for_excel.index)
            for col_name in ["ACÓRDÃO", "RELATÓRIO", "VOTO", "CONCLUSÃO"]:
                if col_name in partes_df.columns:
                    df_for_excel[col_name] = partes_df[col_name]
                else:
                    df_for_excel[col_name] = "" # Adiciona coluna vazia se não extraída
        else:
            logging.warning(f"Coluna 'conteudo_txt' não encontrada. As colunas ACÓRDÃO, RELATÓRIO, VOTO, CONCLUSÃO não serão adicionadas.")
            for col_name in ["ACÓRDÃO", "RELATÓRIO", "VOTO", "CONCLUSÃO"]:
                 df_for_excel[col_name] = ""

        # Garantir a ordem final das colunas
        # Filtra FINAL_EXCEL_COLUMN_ORDER para incluir apenas colunas que existem em df_for_excel
        # Isso evita erro se alguma coluna esperada não pôde ser criada (ex: LINK se conteudo_id_s faltar)
        final_columns_present = [col for col in FINAL_EXCEL_COLUMN_ORDER if col in df_for_excel.columns]
        # Adiciona quaisquer outras colunas que possam existir em df_for_excel mas não estão em FINAL_EXCEL_COLUMN_ORDER
        # para não perdê-las, embora o ideal é que FINAL_EXCEL_COLUMN_ORDER seja completo.
        # other_existing_columns = [col for col in df_for_excel.columns if col not in final_columns_present]
        # df_for_excel = df_for_excel[final_columns_present + other_existing_columns]
        # Simplificando: reindex para a ordem desejada, colunas não presentes em df_for_excel serão ignoradas se não especificarmos fill_value
        # Ou, para garantir que todas as colunas de FINAL_EXCEL_COLUMN_ORDER estejam lá, mesmo que vazias:
        df_for_excel = df_for_excel.reindex(columns=FINAL_EXCEL_COLUMN_ORDER, fill_value='')

        with pd.ExcelWriter(filename, engine='xlsxwriter') as writer:
            df_for_excel.to_excel(writer, index=False, sheet_name='Sheet1')
            workbook  = writer.book
            worksheet = writer.sheets['Sheet1']

            # Formata a coluna 'LINK' como hyperlink clicável
            if 'LINK' in df_for_excel.columns:
                link_col_idx = df_for_excel.columns.get_loc('LINK')
                # Itera usando o índice do DataFrame (base 0)
                for row_num_df in df_for_excel.index:
                    # Linha de dados correspondente no Excel (base 1, após o cabeçalho)
                    excel_data_row = row_num_df + 1
                    url = df_for_excel.loc[row_num_df, 'LINK']
                    # Verifica se a URL não é NaN e não é uma string vazia/apenas espaços
                    if pd.notna(url) and str(url).strip():
                        worksheet.write_url(excel_data_row, link_col_idx, str(url)) # Usa a própria URL como texto do link

        logging.info(f"Relatório Excel '{filename}' criado com sucesso com {len(df_for_excel)} linhas.")
        return True
    except Exception as e:
        logging.error(f"Erro ao criar arquivo Excel '{filename}': {e}")
        return False


def safe_parse_datetime(value):
    """Tenta converter strings em objetos datetime de forma resiliente."""
    if isinstance(value, datetime):
        return value
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None

    candidates = {
        text,
        text.replace("Z", "+00:00"),
        text.replace("Z", ""),
        text.replace("T", " "),
    }

    for candidate in candidates:
        try:
            return datetime.fromisoformat(candidate)
        except ValueError:
            continue

    normalized = text.replace("T", " ").replace("Z", "").split(".")[0]
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%Y/%m/%d",
        "%Y%m%d",
    ):
        try:
            return datetime.strptime(normalized, fmt)
        except ValueError:
            continue
    return None


def format_display_date(value, with_time=False):
    """Formata uma data para exibição amigável."""
    parsed = safe_parse_datetime(value)
    if not parsed:
        return value if value else ""
    if with_time:
        return parsed.strftime("%d/%m/%Y às %H:%M")
    return parsed.strftime("%d/%m/%Y")


def truncate_text(text, max_length=320):
    """Normaliza espaços e limita o tamanho do texto."""
    if not text:
        return ""
    normalized = " ".join(str(text).split())
    if len(normalized) <= max_length:
        return normalized
    return normalized[: max_length - 3].rstrip() + "..."


def normalize_text_for_match(text: str) -> str:
    """Remove acentos e baixa caixa para comparações mais robustas em e-mail/DB."""
    if text is None:
        return ""
    s = str(text)
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.lower()


def prepare_card_dataset(df_irpj_novas, df_lei_bem_novas):
    """
    Monta o conjunto de dados para renderização dos cards (detalhes + categorias/keywords).
    Retorna (cards_list, summary_info).
    """
    datasets = [
        ("IRPJ/CSLL", df_irpj_novas),
        ("Lei do Bem", df_lei_bem_novas),
    ]
    cards_map = {}

    for category, df in datasets:
        if df is None or df.empty:
            continue
        for _, row in df.iterrows():
            numero = str(row.get("numero_decisao_s") or "").strip()
            if not numero:
                continue

            card = cards_map.setdefault(
                numero,
                {
                    "numero_decisao_s": numero,
                    "categorias": set(),
                    "matching_keywords": set(),
                },
            )
            card["categorias"].add(category)
            keyword = row.get("matching_keyword")
            if isinstance(keyword, str) and keyword.strip():
                card["matching_keywords"].add(keyword.strip())

            for col in [
                "dt_publicacao_tdt",
                "numero_processo_s",
                "ementa_s",
                "conteudo_txt",
                "nome_arquivo_pdf_s",
                "camara_s",
                "secao_s",
                "turma_s",
                "conteudo_id_s",
            ]:
                value = row.get(col)
                if pd.notna(value) and not card.get(col):
                    card[col] = str(value)

    if cards_map:
        try:
            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()
            placeholders = ", ".join(["?"] * len(cards_map))
            query = f'''
                SELECT
                    "numero_decisao_s",
                    "inserido_em",
                    "conteudo_id_s",
                    "nome_arquivo_pdf_s",
                    "numero_processo_s",
                    "ementa_s",
                    "conteudo_txt",
                    "dt_publicacao_tdt",
                    "camara_s",
                    "secao_s",
                    "turma_s"
                FROM {TABLE_NAME}
                WHERE "numero_decisao_s" IN ({placeholders})
            '''
            cursor.execute(query, list(cards_map.keys()))
            columns = [col[0] for col in cursor.description]
            for db_row in cursor.fetchall():
                record = dict(zip(columns, db_row))
                numero = record.get("numero_decisao_s")
                if not numero or numero not in cards_map:
                    continue
                card = cards_map[numero]
                for field, value in record.items():
                    if field == "numero_decisao_s" or value in (None, ""):
                        continue
                    if not card.get(field):
                        card[field] = str(value)
        except sqlite3.Error as exc:
            logging.error(f"Erro ao recuperar dados para renderização dos cards: {exc}")
        finally:
            if 'conn' in locals():
                conn.close()

    cards_list = list(cards_map.values())
    for card in cards_list:
        card["categorias"] = sorted({c for c in card.get("categorias", set()) if c})
        card["matching_keywords"] = sorted({k for k in card.get("matching_keywords", set()) if k})

    def sort_key(item):
        primary_dt = safe_parse_datetime(item.get("dt_publicacao_tdt"))
        fallback_dt = safe_parse_datetime(item.get("inserido_em"))
        chosen_dt = primary_dt or fallback_dt
        if isinstance(chosen_dt, datetime):
            if chosen_dt.tzinfo is not None and chosen_dt.tzinfo.utcoffset(chosen_dt) is not None:
                chosen_dt = chosen_dt.replace(tzinfo=None)
        else:
            chosen_dt = datetime.min
        return (chosen_dt, item.get("numero_decisao_s") or "")

    cards_list.sort(key=sort_key, reverse=True)

    irpj_count = len(df_irpj_novas.index) if df_irpj_novas is not None and not df_irpj_novas.empty else 0
    lei_bem_count = len(df_lei_bem_novas.index) if df_lei_bem_novas is not None and not df_lei_bem_novas.empty else 0

    timestamps = [
        safe_parse_datetime(card.get("inserido_em"))
        for card in cards_list
        if card.get("inserido_em")
    ]
    latest_timestamp = max(timestamps) if timestamps else datetime.now()

    summary_info = {
        "total": len(cards_list),
        "irpj": irpj_count,
        "lei_bem": lei_bem_count,
        "updated_label": format_display_date(latest_timestamp, with_time=True),
    }
    return cards_list, summary_info


def render_list_email_html(cards, summary_info):
    """Renderiza o corpo do e-mail com resumo e listas estilizadas conforme o guia."""
    accent_palette = ["#0B6A9B", "#8957E5", "#C75000", "#0B8B6A"]
    pills = [
        f'<span style="display:inline-block; background:#eef2ff; border-radius:999px; padding:7px 16px; font-size:13px; font-weight:600; letter-spacing:0.02em; color:#0b3d91; margin-right:12px; margin-bottom:12px;">Atualizado em {html.escape(summary_info.get("updated_label", ""))}</span>'
    ]
    if summary_info.get("irpj"):
        pills.append(
            f'<span style="display:inline-block; background:#eef2ff; border-radius:999px; padding:7px 16px; font-size:13px; font-weight:600; letter-spacing:0.02em; color:#0b3d91; margin-right:12px; margin-bottom:12px;">IRPJ/CSLL: {summary_info["irpj"]}</span>'
        )
    if summary_info.get("lei_bem"):
        pills.append(
            f'<span style="display:inline-block; background:#eef2ff; border-radius:999px; padding:7px 16px; font-size:13px; font-weight:600; letter-spacing:0.02em; color:#0b3d91; margin-right:12px; margin-bottom:12px;">Lei do Bem: {summary_info["lei_bem"]}</span>'
        )

    category_order = ["IRPJ/CSLL", "Lei do Bem"]
    grouped_cards = {category: [] for category in category_order}
    grouped_cards["Outros"] = []

    for card in cards:
        categories = card.get("categorias") or []
        assigned = False
        for category in category_order:
            if category in categories:
                grouped_cards[category].append(card)
                assigned = True
        if not assigned:
            grouped_cards["Outros"].append(card)

    summary_html = f"""
            <tr>
              <td>
                <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate; border-spacing:0;">
                  <tr>
                    <td style="width:100%; background-color:#ffffff; border-radius:24px; border:1px solid #dbe3f0; border-top:6px solid #0b3d91; padding:36px; color:#1f273b; box-shadow:0 18px 32px rgba(15, 35, 95, 0.12);">
                      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate; border-spacing:0;">
                        <tr>
                          <td style="text-transform:uppercase; letter-spacing:0.14em; font-size:12px; font-weight:700; color:#0b3d91; padding-bottom:14px;">
                            Monitoramento CARF
                          </td>
                        </tr>
                        <tr>
                          <td style="font-size:30px; font-weight:700; letter-spacing:0.01em; padding-bottom:12px; color:#0b1f52;">
                            Novas decisões identificadas
                          </td>
                        </tr>
                        <tr>
                          <td style="font-size:18px; font-weight:500; padding-bottom:18px; color:#1f273b;">
                            <span style="font-size:32px; font-weight:700; color:#0b3d91;">{summary_info.get("total", 0)}</span> decisões relevantes encontradas
                          </td>
                        </tr>
                        <tr>
                          <td style="font-size:15px; color:#334155; padding-bottom:20px;">
                            Conteúdo consolidado automaticamente para facilitar a análise dos temas de IRPJ/CSLL e Lei do Bem publicados pelo CARF.
                          </td>
                        </tr>
                        <tr>
                          <td style="padding-bottom:20px;">{''.join(pills)}</td>
                        </tr>
                        <tr>
                          <td>
                            <a href="https://carf.fazenda.gov.br/sincon/public/pages/ConsultarJurisprudencia/listaJurisprudencia.jsf" target="_blank" rel="noopener" style="display:inline-block; background-color:#0b3d91; color:#ffffff; text-decoration:none; font-weight:700; padding:10px 22px; border-radius:999px; box-shadow:0 16px 30px rgba(11, 61, 145, 0.22);">Acessar portal oficial</a>
                          </td>
                        </tr>
                      </table>
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
    """

    sections_html = []
    section_index = 0
    for category in category_order + ["Outros"]:
        items = [card for card in grouped_cards.get(category, []) if card]
        if not items:
            continue

        accent = accent_palette[section_index % len(accent_palette)]
        section_index += 1

        rows_html = []
        for idx_item, card in enumerate(items):
            row_bg = "#fff7ec" if idx_item % 2 == 1 else "#ffffff"
            index_label = f"#{idx_item + 1:02d}"
            numero_decisao = html.escape(card.get("numero_decisao_s", ""))
            data_publicacao = format_display_date(card.get("dt_publicacao_tdt"))
            orgao = html.escape(card.get("camara_s") or card.get("secao_s") or "")

            pdf_name = card.get("nome_arquivo_pdf_s")
            conteudo_id = card.get("conteudo_id_s")
            url = ""
            if pdf_name:
                url = f"https://acordaos.economia.gov.br/acordaos2/pdfs/processados/{html.escape(pdf_name)}"
            elif conteudo_id:
                url = f"https://carf.fazenda.gov.br/sincon/public/pages/ConsultarJurisprudencia/listaJurisprudencia.jsf?idAcordao={html.escape(conteudo_id)}"

            metadata_parts = []
            if data_publicacao:
                metadata_parts.append(f"📅 {html.escape(data_publicacao)}")
            if orgao:
                metadata_parts.append(f"🏛️ {orgao}")
            metadata_html = " · ".join(metadata_parts)

            if url:
                link_open = f'<a href="{url}" target="_blank" rel="noopener" style="display:block; text-decoration:none; color:#1f273b;">'
                link_close = "</a>"
            else:
                link_open = '<div style="display:block; color:#1f273b;">'
                link_close = "</div>"

            rows_html.append(
                f"""
                        <tr>
                          <td style="padding:14px 28px; background:{row_bg}; border-top:1px solid #dbe3f0;">
                            <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate; border-spacing:0;">
                              <tr>
                                <td style="padding-right:14px; white-space:nowrap;">
                                  <span style="display:inline-block; background:{accent}; color:#ffffff; font-size:13px; font-weight:700; letter-spacing:0.08em; padding:5px 12px; border-radius:999px;">{index_label}</span>
                                </td>
                                <td style="font-size:0; text-align:left;">
                                  {link_open.replace('display:block;', 'display:block; text-align:left;')}
                                    <span style="display:inline-block; font-size:17px; font-weight:700; color:#0b3d91;">{numero_decisao}</span>
                                    {f'<span style="display:inline-block; font-size:14px; color:#334155; margin-left:12px;">{metadata_html}</span>' if metadata_html else ''}
                                  {link_close}
                                </td>
                              </tr>
                            </table>
                          </td>
                        </tr>
                """
            )

        sections_html.append(
            f"""
            <tr><td style="height:26px; line-height:26px;">&nbsp;</td></tr>
            <tr>
              <td style="padding:0;">
                <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%; border-collapse:separate; border-spacing:0;">
                  <tr>
                    <td style="background:#ffffff; border:1px solid #dbe3f0; border-left:8px solid {accent}; border-radius:22px; box-shadow:0 22px 40px rgba(15, 23, 42, 0.12);">
                      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate; border-spacing:0;">
                        <tr>
                          <td style="padding:28px 32px 12px;">
                            <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate; border-spacing:0;">
                              <tr>
                                <td style="font-size:22px; font-weight:700; color:#0b1f52;">{html.escape(category)}</td>
                                <td style="text-align:right; font-size:14px; color:#334155;">
                                  <span style="display:inline-block; background:rgba(11, 61, 145, 0.08); color:#0b3d91; padding:6px 14px; border-radius:999px; font-size:13px; font-weight:600;">{len(items)} decisão(es)</span>
                                </td>
                              </tr>
                            </table>
                          </td>
                        </tr>
{''.join(rows_html)}
                        <tr>
                          <td style="height:8px; line-height:8px;">&nbsp;</td>
                        </tr>
                      </table>
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
            """
        )

    footer_html = """
            <tr><td style="height:24px; line-height:24px;">&nbsp;</td></tr>
            <tr>
              <td>
                <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate; border-spacing:0;">
                  <tr>
                    <td style="text-align:center; padding:18px; font-size:13px; color:#777; background-color:#ffffff; border:1px solid #e0e0e0; border-radius:16px;">
                      <div style="font-size:20px; margin-bottom:8px; color:#0b3d91;">📊 Monitoramento Fiscal</div>
                      <p style="margin:5px 0;">Este e-mail foi gerado automaticamente pelo robô CARF para agilizar a triagem das decisões recentes.</p>
                      <p style="margin:5px 0;">Caso tenha dúvidas ou precise de suporte, responda a este e-mail.</p>
                      <p style="font-size:12px; color:#999; margin-top:10px; padding-top:8px; border-top:1px dotted #ddd;">&copy; Sterling Corp · Automação Tributária</p>
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
    """

    final_html = f"""<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
  <head>
    <meta http-equiv="Content-Type" content="text/html; charset=UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <title>Monitoramento CARF - Relatório de decisões</title>
  </head>
  <body style="margin:0; padding:0; background-color:#f5f5f5; font-family:'Segoe UI','Helvetica Neue',Arial,sans-serif; color:#1f273b;">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="width:100%; background-color:#f5f5f5; border-collapse:collapse;">
      <tr>
        <td align="center" style="padding:28px 8px;">
          <table role="presentation" width="880" cellpadding="0" cellspacing="0" style="width:100%; max-width:880px; border-collapse:separate; border-spacing:0;">
{summary_html}
{''.join(sections_html)}
{footer_html}
          </table>
        </td>
      </tr>
    </table>
  </body>
</html>"""

    return final_html

def send_email_report(sender, password, receivers, subject, body, attachments):
    """Envia um email com anexos via Gmail para múltiplos destinatários."""
    message = MIMEMultipart()
    message['From'] = sender
    message['To'] = ", ".join(receivers)  # Junta todos os emails com vírgula
    message['Subject'] = subject

    message.attach(MIMEText(body, 'html'))

    # Só anexa arquivos se existirem
    if attachments:
        valid_attachments = []
        for f in attachments:
            if f and os.path.exists(f): # Verifica se o arquivo existe
                valid_attachments.append(f)
            else:
                logging.warning(f"Arquivo anexo não encontrado ou inválido, pulando: {f}")

        for f in valid_attachments:
            try:
                with open(f, "rb") as fil:
                    part = MIMEApplication(
                        fil.read(),
                        Name=os.path.basename(f)
                    )
                part['Content-Disposition'] = f'attachment; filename="{os.path.basename(f)}"'
                message.attach(part)
                logging.info(f"Anexando arquivo: {f}")
            except Exception as e:
                logging.error(f"Erro ao anexar o arquivo {f}: {e}")
                # Continua tentando anexar outros arquivos

    try:
        server = smtplib.SMTP('smtp.gmail.com', 587)
        server.starttls()
        server.login(sender, password)
        text = message.as_string()
        server.sendmail(sender, receivers, text)  # Envia para todos os destinatários
        server.quit()
        logging.info(f"Email enviado com sucesso para {', '.join(receivers)}!")
    except smtplib.SMTPAuthenticationError as e:
        logging.error(f"Erro de autenticação SMTP: {e}. Verifique o email/senha (ou senha de app) e as permissões da conta.")
    except Exception as e:
        logging.error(f"Erro ao enviar email: {e}")

# --- Execução Principal ---
if __name__ == "__main__":
    # Iniciando o temporizador
    start_time = time.time()
    
    logging.info("--- Iniciando Robô CARF ---")
    setup_database()

    # 1. Obter contagem atual do banco de dados
    db_count = get_database_count()

    # 2. Buscar dados da API
    json_data = fetch_carf_data(CARF_API_URL)

    if not json_data:
        logging.error("Não foi possível obter dados da API. Encerrando.")
        exit()

    # 3. Verificar contagem no JSON
    try:
        json_num_found = int(json_data.get('response', {}).get('numFound', 0))
        logging.info(f"Número de decisões encontradas na API (numFound): {json_num_found}")
    except ValueError:
        logging.error("Não foi possível obter ou converter 'numFound' do JSON. Encerrando.")
        exit()

    # 4. Comparar contagens e decidir se continua
    if json_num_found == db_count:
        logging.info("Nenhuma nova decisão encontrada na API (contagem igual à do banco de dados). Encerrando.")
        exit()
    elif json_num_found < db_count:
         logging.warning(f"A contagem da API ({json_num_found}) é menor que a do banco de dados ({db_count}). Pode indicar um problema na API ou no filtro da URL. Continuando a verificação por IDs...")
         # Continua mesmo assim para garantir que IDs individuais sejam verificados
    else:
         logging.info(f"Novas decisões potencialmente encontradas ({json_num_found} na API vs {db_count} no DB). Processando...")


    # 5. Processar e armazenar novas decisões
    new_decision_ids = process_and_store_decisions(json_data)

    if not new_decision_ids:
        logging.info("Nenhuma nova decisão foi efetivamente inserida no banco de dados (podem ser duplicatas ou erros).")
        # Envia email informando ausência de novas decisões
        email_body = (
            f"Olá,<br><br>"
            f"Informamos que não foram encontradas novas decisões do CARF sobre os temas de IRPJ-CSLL e Lei do Bem na semana "
            f"({datetime.now().strftime('%d/%m/%Y')}).<br><br>"
            f"Atenciosamente,<br>Robô CARF"
        )
        send_email_report(
            EMAIL_SENDER,
            EMAIL_PASSWORD,
            EMAIL_RECEIVERS,
            f"Sem novas decisões CARF - {datetime.now().strftime('%d/%m/%Y')}",
            email_body,
            []
        )
        logging.info("Email enviado informando ausência de novas decisões.")
        logging.info("--- Robô CARF Finalizado ---")
        exit()

    logging.info(f"IDs das novas decisões inseridas: {new_decision_ids}")

    # --- Geração de Relatórios e Email (Apenas se houver novas decisões) ---
    files_to_email = []

    # 6. Busca e Relatório IRPJ/CSLL
    logging.info("Buscando decisões de IRPJ/CSLL...")
    df_irpj_total = search_decisions(KEYWORDS_IRPJ_CSLL)
    create_excel_report(df_irpj_total, "Decisoes_CARF_IRPJ_CSLL_Total.xlsx")
    df_irpj_novas = search_decisions(KEYWORDS_IRPJ_CSLL, new_decision_ids)
    # Filtro para secao_s em df_irpj_novas: Ignorar seções indesejadas
    secoes_a_ignorar = [
        "Segunda Seção de Julgamento",
        "Terceira Seção De Julgamento"
    ]
    if not df_irpj_novas.empty and 'secao_s' in df_irpj_novas.columns:
        original_count_irpj = len(df_irpj_novas)
        df_irpj_novas = df_irpj_novas[~df_irpj_novas['secao_s'].astype(str).str.strip().isin(secoes_a_ignorar)]
        logging.info(f"Filtrado df_irpj_novas por 'secao_s'. De {original_count_irpj} para {len(df_irpj_novas)} linhas.")
    
    # Adiciona a coluna LINK para IRPJ/CSLL Novas e a posiciona como primeira coluna
    if not df_irpj_novas.empty:
        df_irpj_novas.insert(0, 'LINK', df_irpj_novas['nome_arquivo_pdf_s'].apply(
            lambda x: f"https://acordaos.economia.gov.br/acordaos2/pdfs/processados/{x}" if pd.notna(x) and x else ''
        ))
    if create_excel_report(df_irpj_novas, "Decisoes_CARF_IRPJ_CSLL_Novas.xlsx"):
         files_to_email.append("Decisoes_CARF_IRPJ_CSLL_Novas.xlsx")

    # 7. Busca e Relatório Lei do Bem
    logging.info("Buscando decisões da Lei do Bem...")
    df_lei_bem_total = search_decisions(KEYWORDS_LEI_BEM)
    create_excel_report(df_lei_bem_total, "Decisoes_CARF_Lei_do_Bem_Total.xlsx")
    df_lei_bem_novas = search_decisions(KEYWORDS_LEI_BEM, new_decision_ids)
    # Filtro para secao_s em df_lei_bem_novas: Ignorar seções indesejadas
    secoes_a_ignorar = [
        "Segunda Seção de Julgamento",
        "Terceira Seção De Julgamento"
    ]
    if not df_lei_bem_novas.empty and 'secao_s' in df_lei_bem_novas.columns:
        original_count_lei = len(df_lei_bem_novas)
        df_lei_bem_novas = df_lei_bem_novas[~df_lei_bem_novas['secao_s'].astype(str).str.strip().isin(secoes_a_ignorar)]
        logging.info(f"Filtrado df_lei_bem_novas por 'secao_s'. De {original_count_lei} para {len(df_lei_bem_novas)} linhas.")

    # Adiciona a coluna LINK para Lei do Bem Novas e a posiciona como primeira coluna
    if not df_lei_bem_novas.empty:
        df_lei_bem_novas.insert(0, 'LINK', df_lei_bem_novas['nome_arquivo_pdf_s'].apply(
            lambda x: f"https://acordaos.economia.gov.br/acordaos2/pdfs/processados/{x}" if pd.notna(x) and x else ''
        ))
    if create_excel_report(df_lei_bem_novas, "Decisoes_CARF_Lei_do_Bem_Novas.xlsx"):
        files_to_email.append("Decisoes_CARF_Lei_do_Bem_Novas.xlsx")

    # 8. Enviar Email com Relatórios Novos ou aviso de ausência
    cards, summary_info = prepare_card_dataset(df_irpj_novas, df_lei_bem_novas)
    if cards:
        email_body = render_list_email_html(cards, summary_info)
        send_email_report(
            EMAIL_SENDER,
            EMAIL_PASSWORD,
            EMAIL_RECEIVERS,
            EMAIL_SUBJECT,
            email_body,
            files_to_email
        )
    else:
        # Envia email informando ausência de novas decisões
        email_body = f"""
        <html>
        <body>
            <p>Olá,</p>
            <p>Informamos que não foram encontradas novas decisões do CARF sobre os temas de IRPJ-CSLL e Lei do Bem na semana ({datetime.now().strftime('%d/%m/%Y')}).</p>
            <p>Atenciosamente,<br>Robô CARF</p>
        </body>
        </html>
        """
        send_email_report(
            EMAIL_SENDER,
            EMAIL_PASSWORD,
            EMAIL_RECEIVERS,
            EMAIL_SUBJECT,
            email_body,
            []
        )
        logging.info("Email enviado informando ausência de novas decisões.")

    # Calculando e exibindo o tempo de execução
    end_time = time.time()
    execution_time = end_time - start_time
    minutes = int(execution_time // 60)
    seconds = int(execution_time % 60)
    logging.info(f"Tempo de execução: {minutes} minuto(s) e {seconds} segundo(s)")
    logging.info("--- Robô CARF Finalizado ---")
