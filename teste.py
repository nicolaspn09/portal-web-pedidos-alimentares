import psycopg2
from psycopg2 import OperationalError, Error

try:
    conn = psycopg2.connect(
        host = 'REMOVED',  # ou o endereço IP do seu servidor se não for localhost
        database = 'REMOVED',
        user = 'REMOVED',
        password = 'REMOVED_FOR_GITHUB'
    )
    print("Conexão bem-sucedida com o PostgreSQL!")
    # Faça algo com a conexão aqui
except OperationalError as e:
    print(f"Ocorreu um erro operacional: {e}")
except Error as e:
    print(f"Ocorreu um erro: {e}")
