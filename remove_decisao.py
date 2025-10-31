import sqlite3
import os

# --- Configurações ---
DB_FOLDER = "."
DB_FILENAME = "carf_decisoes.db"
TABLE_NAME = "decisoes"
PRIMARY_KEY_COLUMN = "numero_decisao_s" # Coluna usada para identificar a decisão
TIMESTAMP_COLUMN = "inserido_em" # Coluna usada para rastrear a execução de inclusão

# Constrói o caminho completo para o banco de dados
db_path = os.path.join(DB_FOLDER, DB_FILENAME)

def delete_decision_by_id(db_filepath, table, key_column, decision_id):
    """Deleta uma decisão específica pelo seu ID (chave primária)."""
    conn = None
    deleted_count = 0
    try:
        if not os.path.exists(db_filepath):
            print(f"ERRO: Arquivo do banco de dados não encontrado em '{db_filepath}'")
            return 0

        conn = sqlite3.connect(db_filepath)
        cursor = conn.cursor()

        # Verifica se a decisão existe antes de tentar deletar
        check_query = f"SELECT 1 FROM {table} WHERE \"{key_column}\" = ?"
        cursor.execute(check_query, (decision_id,))
        exists = cursor.fetchone()

        if not exists:
            print(f"INFO: Decisão com ID '{decision_id}' não encontrada na tabela '{table}'. Nenhuma exclusão realizada.")
            return 0

        # Deleta a decisão
        delete_query = f"DELETE FROM {table} WHERE \"{key_column}\" = ?"
        cursor.execute(delete_query, (decision_id,))
        deleted_count = cursor.rowcount # Número de linhas afetadas

        conn.commit() # Salva as alterações

        if deleted_count > 0:
            print(f"SUCESSO: Decisão com ID '{decision_id}' excluída da tabela '{table}'.")
        else:
            # Isso não deveria acontecer se a verificação acima funcionou, mas por segurança
            print(f"AVISO: A exclusão da decisão '{decision_id}' não afetou nenhuma linha (talvez já removida?).")

    except sqlite3.Error as e:
        print(f"ERRO SQLite: {e}")
        if conn:
            conn.rollback() # Desfaz em caso de erro
        deleted_count = 0 # Garante que não retorne sucesso em caso de erro
    except Exception as e:
        print(f"ERRO inesperado: {e}")
        if conn:
            conn.rollback()
        deleted_count = 0
    finally:
        if conn:
            conn.close()
            # print("INFO: Conexão com o banco de dados fechada.") # Opcional
    return deleted_count

def delete_last_execution_decisions(db_filepath, table, timestamp_column):
    """Remove todas as decisões vinculadas ao timestamp mais recente de inserção."""
    conn = None
    try:
        if not os.path.exists(db_filepath):
            print(f"ERRO: Arquivo do banco de dados não encontrado em '{db_filepath}'")
            return 0

        conn = sqlite3.connect(db_filepath)
        cursor = conn.cursor()

        cursor.execute(f"PRAGMA table_info({table})")
        existing_columns = {row[1] for row in cursor.fetchall()}
        if timestamp_column not in existing_columns:
            print(f"ERRO: Coluna '{timestamp_column}' não encontrada na tabela '{table}'. Execute o robô para atualizar a estrutura do banco.")
            return 0

        cursor.execute(
            f"""
            SELECT "{timestamp_column}", COUNT(*)
            FROM {table}
            WHERE "{timestamp_column}" IS NOT NULL
            GROUP BY "{timestamp_column}"
            ORDER BY "{timestamp_column}" DESC
            LIMIT 1
            """
        )
        last_run = cursor.fetchone()
        if not last_run:
            print("INFO: Nenhuma execução com novas decisões foi encontrada para remoção.")
            return 0

        last_timestamp, decision_count = last_run
        print(f"Última execução registrada: {last_timestamp} ({decision_count} decisões).")
        confirm = input("Confirma a exclusão dessas decisões? (s/N): ").strip().lower()
        if confirm != "s":
            print("Operação cancelada pelo usuário.")
            return 0

        cursor.execute(
            f'DELETE FROM {table} WHERE "{timestamp_column}" = ?', (last_timestamp,)
        )
        deleted_count = cursor.rowcount
        conn.commit()

        if deleted_count > 0:
            print(f"SUCESSO: {deleted_count} decisões da execução '{last_timestamp}' foram excluídas.")
        else:
            print("AVISO: Nenhuma decisão foi removida. Verifique os dados.")
        return deleted_count

    except sqlite3.Error as e:
        print(f"ERRO SQLite: {e}")
        if conn:
            conn.rollback()
        return 0
    except Exception as e:
        print(f"ERRO inesperado: {e}")
        if conn:
            conn.rollback()
        return 0
    finally:
        if conn:
            conn.close()

# --- Execução Principal ---
if __name__ == "__main__":
    print(f"Este script acessa o banco de dados: '{db_path}'")
    print("Selecione a operação desejada:")
    print("1 - Excluir decisão específica pelo número")
    print("2 - Excluir todas as decisões da última execução")
    option = input("Opção (1/2): ").strip()

    if option == "1":
        decision_to_delete = input(f"Informe o '{PRIMARY_KEY_COLUMN}' da decisão que deseja excluir: ").strip()
        if not decision_to_delete:
            print("Nenhum ID de decisão fornecido. Saindo.")
        else:
            delete_decision_by_id(db_path, TABLE_NAME, PRIMARY_KEY_COLUMN, decision_to_delete)
    elif option == "2":
        delete_last_execution_decisions(db_path, TABLE_NAME, TIMESTAMP_COLUMN)
    else:
        print("Opção inválida. Nenhuma ação executada.")

    print("\nProcesso finalizado.")
