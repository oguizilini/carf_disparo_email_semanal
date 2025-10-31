import sqlite3
from datetime import datetime
import requests
import json

def analyze_decisions():
    try:
        # Connect to the database
        conn = sqlite3.connect('carf_decisoes.db')
        cursor = conn.cursor()
        
        # Count total decisions
        cursor.execute("SELECT COUNT(*) FROM decisoes")
        total_decisions = cursor.fetchone()[0]
        
        # Count decisions by chamber
        cursor.execute("""
            SELECT camara_s, COUNT(*) as count 
            FROM decisoes 
            GROUP BY camara_s 
            ORDER BY count DESC
        """)
        chamber_counts = cursor.fetchall()
        
        # Count decisions by section
        cursor.execute("""
            SELECT secao_s, COUNT(*) as count 
            FROM decisoes 
            GROUP BY secao_s 
            ORDER BY count DESC
        """)
        section_counts = cursor.fetchall()
        
        # Check for duplicate process numbers
        cursor.execute("""
            SELECT numero_processo_s, COUNT(*) as count 
            FROM decisoes 
            GROUP BY numero_processo_s 
            HAVING count > 1
        """)
        duplicates = cursor.fetchall()
        
        # Close the connection
        conn.close()
        
        # Print results
        print("\n=== Análise Detalhada das Decisões CARF ===")
        print(f"Total de decisões armazenadas: {total_decisions:,}")
        
        print("\nDistribuição por Câmara:")
        for chamber, count in chamber_counts:
            print(f"- {chamber}: {count:,}")
            
        print("\nDistribuição por Seção:")
        for section, count in section_counts:
            print(f"- {section}: {count:,}")
            
        if duplicates:
            print("\nProcessos com duplicatas:")
            for process, count in duplicates:
                print(f"- Processo {process}: {count} ocorrências")
        
        print("\n========================================\n")
        
    except sqlite3.Error as e:
        print(f"Erro ao acessar o banco de dados: {e}")
    except Exception as e:
        print(f"Erro inesperado: {e}")

def analyze_missing_decisions():
    try:
        # Connect to the database
        conn = sqlite3.connect('carf_decisoes.db')
        cursor = conn.cursor()
        
        # Get all decision numbers from database
        cursor.execute("SELECT numero_decisao_s FROM decisoes")
        db_decisions = set(row[0] for row in cursor.fetchall())
        
        # Fetch decisions from API
        url = "https://acordaos.economia.gov.br/solr/acordaos2_shard13_replica_n75/browse?&q=&fq=ano_publicacao_s:%222025%22&rows=100000&wt=json"
        response = requests.get(url, verify=False)
        api_data = response.json()
        
        # Get numFound from API
        num_found = api_data.get('response', {}).get('numFound', 0)
        
        # Get all decision numbers from API
        api_decisions = set()
        for doc in api_data.get('response', {}).get('docs', []):
            if 'numero_decisao_s' in doc:
                api_decisions.add(doc['numero_decisao_s'])
        
        # Find missing decisions
        missing_decisions = api_decisions - db_decisions
        
        # Print analysis
        print("\n=== Análise de Decisões Faltantes ===")
        print(f"Total de decisões na API (numFound): {num_found}")
        print(f"Total de decisões retornadas pela API: {len(api_decisions)}")
        print(f"Total de decisões no banco: {len(db_decisions)}")
        print(f"Decisões faltantes: {len(missing_decisions)}")
        
        if num_found != len(api_decisions):
            print(f"\nDiferença entre numFound e documentos retornados: {num_found - len(api_decisions)}")
            print("Isso pode indicar que algumas decisões não estão sendo retornadas pela API.")
        
        if missing_decisions:
            print("\nNúmeros das decisões faltantes:")
            for num in sorted(missing_decisions):
                print(f"- {num}")
                
            # Analyze why these decisions might be missing
            print("\nAnalisando decisões faltantes na API:")
            for num in missing_decisions:
                for doc in api_data.get('response', {}).get('docs', []):
                    if doc.get('numero_decisao_s') == num:
                        print(f"\nDecisão {num}:")
                        print(f"- Câmara: {doc.get('camara_s', 'N/A')}")
                        print(f"- Data Publicação: {doc.get('dt_publicacao_tdt', 'N/A')}")
                        print(f"- Processo: {doc.get('numero_processo_s', 'N/A')}")
                        break
        
        print("\n===================================")
        
    except sqlite3.Error as e:
        print(f"Erro ao acessar o banco de dados: {e}")
    except requests.exceptions.RequestException as e:
        print(f"Erro ao acessar a API: {e}")
    except Exception as e:
        print(f"Erro inesperado: {e}")
    finally:
        if 'conn' in locals():
            conn.close()

if __name__ == "__main__":
    analyze_decisions()
    analyze_missing_decisions() 