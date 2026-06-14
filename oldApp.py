from flask import Flask, render_template, request, redirect, url_for, session, send_file, jsonify
import csv
import os.path
from datetime import datetime, date
from openpyxl import Workbook
import tempfile
import pandas as pd
import psycopg2
from psycopg2 import sql
from dotenv import load_dotenv

load_dotenv()  # Carrega variáveis de ambiente do arquivo .env, se existir

app = Flask(__name__)
app.secret_key = 'sua_chave_secreta'

class Usuario:
    def __init__(self, username, senha, tipo):
        self.username = username
        self.senha = senha
        self.tipo = tipo  # 'master' ou 'normal'

class Pedido:
    def __init__(self, id, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username, status='Solicitado'):
        self.id = id
        self.data = data
        self.quantidade = quantidade
        self.nome_cliente = nome_cliente
        self.descricao = descricao
        self.destino = destino
        self.desconto = desconto
        self.valor = float(valor)
        self.username = username
        self.status = status

def get_db_connection():
    """
    Estabelece uma conexão com o banco de dados PostgreSQL.
    """
    try:
        conn = psycopg2.connect(
            host=os.getenv("HOST"),
            database=os.getenv("DATABASE"),
            user=os.getenv("USER"),
            password=os.getenv("PASSWORD")
        )
        return conn
    except psycopg2.OperationalError as e:
        print("Erro ao conectar ao banco de dados:", e)
        raise

def alterar_status_usuario(username, novo_tipo):
    """
    Altera o tipo (status) de um usuário no banco de dados.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute(sql.SQL('UPDATE {}.usuarios SET tipo = %s WHERE username = %s').format(sql.Identifier('SitePedidos')), (novo_tipo, username))
        conn.commit()
    except Exception as e:
        print(f"Erro ao alterar status do usuário: {e}")
        conn.rollback()
    finally:
        cur.close()
        conn.close()

def carregar_usuarios():
    """
    Carrega todos os usuários do banco de dados.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    usuarios = []
    try:
        cur.execute(sql.SQL('SELECT username, senha, tipo FROM {}.usuarios').format(sql.Identifier('SitePedidos')))
        rows = cur.fetchall()
        for row in rows:
            usuarios.append(Usuario(row[0], row[1], row[2]))
    except Exception as e:
        print(f"Erro ao carregar usuários: {e}")
    finally:
        cur.close()
        conn.close()
    return usuarios

def salvar_usuarios(usuarios):
    """
    Salva (ou atualiza) a lista de usuários no banco de dados.
    Esta função atualmente limpa e insere, o que pode não ser ideal para grandes volumes.
    Uma abordagem de UPSERT seria melhor para produção.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute(sql.SQL('DELETE FROM {}.usuarios').format(sql.Identifier('SitePedidos')))
        for usuario in usuarios:
            cur.execute(sql.SQL('INSERT INTO {}.usuarios (username, senha, tipo) VALUES (%s, %s, %s)').format(sql.Identifier('SitePedidos')), (usuario.username, usuario.senha, usuario.tipo))
        conn.commit()
    except Exception as e:
        print(f"Erro ao salvar usuários: {e}")
        conn.rollback()
    finally:
        cur.close()
        conn.close()

def carregar_pedidos(username):
    """
    Carrega os pedidos do banco de dados, filtrando por usuário se não for 'master'.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    pedidos = []
    try:
        # Verifica o tipo do usuário
        cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username,))
        tipo_usuario = cur.fetchone()
        if tipo_usuario:
            tipo_usuario = tipo_usuario[0]
        else:
            # Se o usuário não for encontrado, trata como normal para evitar erros
            tipo_usuario = 'normal'

        if tipo_usuario == 'master':
            cur.execute(sql.SQL('SELECT id, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username, status FROM {}.pedidos ORDER BY data DESC').format(sql.Identifier('SitePedidos')))
        else:
            cur.execute(sql.SQL('SELECT id, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username, status FROM {}.pedidos WHERE username = %s ORDER BY data DESC').format(sql.Identifier('SitePedidos')), (username,))

        rows = cur.fetchall()
        for row in rows:
            # Garante que a data seja formatada corretamente
            data_formatada = row[1].strftime('%d/%m/%Y') if isinstance(row[1], (date, datetime)) else str(row[1])
            pedidos.append(Pedido(row[0], data_formatada, row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9]))
    except Exception as e:
        print(f"Erro ao carregar pedidos: {e}")
    finally:
        cur.close()
        conn.close()
    return pedidos

def adicionar_novo_pedido(pedido):
    """
    Adiciona um novo pedido ao banco de dados.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute(sql.SQL('INSERT INTO {}.pedidos (data, quantidade, nome_cliente, descricao, destino, desconto, valor, username, status) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)').format(sql.Identifier('SitePedidos')),
                    (datetime.strptime(pedido.data, '%d/%m/%Y').date(), pedido.quantidade, pedido.nome_cliente, pedido.descricao, pedido.destino, pedido.desconto, pedido.valor, pedido.username, pedido.status))
        conn.commit()
    except Exception as e:
        print(f"Erro ao adicionar pedido: {e}")
        conn.rollback()
    finally:
        cur.close()
        conn.close()

# --- NOVA FUNÇÃO PARA FORMATAR MOEDA BR ---
def formatar_moeda_br(valor):
    """
    Formata um valor float para o formato de moeda brasileiro (R$ X.XXX,XX).
    """
    if valor is None:
        return "R$ 0,00"
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

@app.route('/')
def index():
    """
    Rota da página inicial, verifica o login e o tipo de usuário.
    """
    if 'username' in session:
        username = session['username']
        conn = get_db_connection()
        cur = conn.cursor()
        tipo_usuario = None
        # Adicione esta linha para inicializar a lista de usuários
        usuarios = []
        try:
            cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username,))
            tipo_usuario_result = cur.fetchone()
            if tipo_usuario_result:
                tipo_usuario = tipo_usuario_result[0]
                # Se for master, carregue os usuários aqui para o index.html
                if tipo_usuario == 'master':
                    usuarios = carregar_usuarios() # Reutiliza a função existente
        except Exception as e:
            print(f"Erro ao obter tipo de usuário na rota index: {e}")
        finally:
            cur.close()
            conn.close()
        # Modifique esta linha para passar 'usuarios'
        return render_template('index.html', username=username, tipo_usuario=tipo_usuario, usuarios=usuarios)
    return render_template('index.html', username=None)

# @app.route('/')
# def index():
#     """
#     Rota da página inicial, verifica o login e o tipo de usuário.
#     """
#     if 'username' in session:
#         username = session['username']
#         conn = get_db_connection()
#         cur = conn.cursor()
#         tipo_usuario = None
#         try:
#             cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username,))
#             tipo_usuario_result = cur.fetchone()
#             if tipo_usuario_result:
#                 tipo_usuario = tipo_usuario_result[0]
#         except Exception as e:
#             print(f"Erro ao obter tipo de usuário na rota index: {e}")
#         finally:
#             cur.close()
#             conn.close()
#         return render_template('index.html', username=username, tipo_usuario=tipo_usuario)
#     return render_template('index.html', username=None)

@app.route('/login', methods=['GET', 'POST'])
def login():
    """
    Rota de login para autenticação de usuários.
    """
    if request.method == 'POST':
        username = request.form['username']
        senha = request.form['senha']
        usuarios = carregar_usuarios()
        for usuario in usuarios:
            if usuario.username == username and usuario.senha == senha:
                session['username'] = username
                return redirect(url_for('index'))
        return 'Credenciais inválidas. <a href="/login">Tente novamente</a>'
    return render_template('login.html')

@app.route('/logout')
def logout():
    """
    Rota para deslogar o usuário.
    """
    session.pop('username', None)
    return redirect(url_for('index'))

@app.route('/cadastrar_usuario', methods=['GET', 'POST'])
def cadastrar_usuario():
    """
    Rota para cadastrar um novo usuário.
    """
    if request.method == 'POST':
        username = request.form['username']
        senha = request.form['senha']
        tipo = 'normal'  # Usuários cadastrados via esta rota são 'normal' por padrão
        
        conn = get_db_connection()
        cur = conn.cursor()
        try:
            cur.execute(sql.SQL('INSERT INTO {}.usuarios (username, senha, tipo) VALUES (%s, %s, %s)').format(sql.Identifier('SitePedidos')), (username, senha, tipo))
            conn.commit()
            return redirect(url_for('login'))
        except psycopg2.IntegrityError:
            conn.rollback()
            return 'Nome de usuário já existe. <a href="/cadastrar_usuario">Tente outro</a>'
        except Exception as e:
            conn.rollback()
            return f'Erro ao cadastrar usuário: {e} <a href="/cadastrar_usuario">Tente novamente</a>'
        finally:
            cur.close()
            conn.close()
    return render_template('cadastrar_usuario.html')

@app.route('/alterar_status_usuario', methods=['GET', 'POST'])
def alterar_status_usuario_view():
    """
    Rota para usuários master alterarem o tipo de outros usuários.
    """
    if 'username' not in session:
        return redirect(url_for('login'))
    
    username = session['username']
    conn = get_db_connection()
    cur = conn.cursor()
    tipo_usuario = None
    try:
        cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username,))
        tipo_usuario_result = cur.fetchone()
        if tipo_usuario_result:
            tipo_usuario = tipo_usuario_result[0]
    except Exception as e:
        print(f"Erro ao obter tipo de usuário para alteração de status: {e}")
    finally:
        cur.close()
        conn.close()

    if tipo_usuario != 'master':
        return 'Acesso negado. Apenas usuários master podem alterar o status de outros usuários.'

    if request.method == 'POST':
        username_alterar = request.form['username']
        novo_tipo = request.form['tipo']
        alterar_status_usuario(username_alterar, novo_tipo)
        return redirect(url_for('index'))

    usuarios = carregar_usuarios()
    return render_template('alterar_status_usuario.html', usuarios=usuarios)

@app.route('/adicionar_pedido', methods=['GET', 'POST'])
def adicionar_pedido():
    """
    Rota para adicionar um novo pedido.
    """
    if 'username' not in session:
        return redirect(url_for('login'))

    username_logado = session['username']
    conn = get_db_connection()
    cur = conn.cursor()
    tipo_usuario_logado = None
    try:
        cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username_logado,))
        tipo_usuario_result = cur.fetchone()
        if tipo_usuario_result:
            tipo_usuario_logado = tipo_usuario_result[0]
    except Exception as e:
        print(f"Erro ao obter tipo de usuário em adicionar_pedido: {e}")
    finally:
        cur.close()
        conn.close()

    usuarios = [] # Inicializa a lista de usuários vazia
    if tipo_usuario_logado == 'master': # APENAS se for master, carrega os usuários
        usuarios = carregar_usuarios() # carregar_usuarios() já retorna a lista de objetos Usuario

    if request.method == 'POST':
        data = request.form['data']
        quantidade = int(request.form['quantidade'])
        nome_cliente = request.form['nome_cliente']
        descricao = request.form['descricao']
        destino = request.form['destino']
        desconto = float(request.form['desconto'].replace(',', '.'))
        valor = float(request.form['valor'].replace(',', '.'))

        # Define o username de destino com base no tipo de usuário
        if tipo_usuario_logado == 'master':
            # Se master, pega do formulário (o novo campo select)
            username_destino = request.form['username_destino']
        else:
            # Se não master, vincula ao próprio usuário logado
            username_destino = username_logado

        status = 'Solicitado'

        pedido = Pedido(None, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username_destino, status)
        adicionar_novo_pedido(pedido)
        return redirect(url_for('index'))

    # Isso é crucial: Passar as variáveis para o template no GET request
    return render_template('adicionar_pedido.html', usuarios=usuarios, tipo_usuario=tipo_usuario_logado)

# @app.route('/adicionar_pedido', methods=['GET', 'POST'])
# def adicionar_pedido():
#     """
#     Rota para adicionar um novo pedido.
#     """
#     if 'username' not in session:
#         return redirect(url_for('login'))
    
#     if request.method == 'POST':
#         data = request.form['data']
#         quantidade = int(request.form['quantidade'])
#         nome_cliente = request.form['nome_cliente']
#         descricao = request.form['descricao']
#         destino = request.form['destino']
#         desconto = float(request.form['desconto'].replace(',', '.')) # Garante que o decimal seja com ponto
#         valor = float(request.form['valor'].replace(',', '.')) # Garante que o decimal seja com ponto
#         username = session['username']
#         status = 'Solicitado'
        
#         # O ID será gerado automaticamente pelo SERIAL no banco de dados
#         pedido = Pedido(None, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username, status)
#         adicionar_novo_pedido(pedido) # Usa a nova função para adicionar ao banco
#         return redirect(url_for('index'))
    
#     return render_template('adicionar_pedido.html')


@app.route('/pedidos', methods=['POST', 'GET'])
def pedidos():
    """
    Rota para visualizar e filtrar pedidos.
    """
    if 'username' not in session:
        return redirect(url_for('login'))
    
    username = session['username']
    
    data_inicial = request.args.get('data_inicial', request.form.get('data_inicial', ''))
    data_final = request.args.get('data_final', request.form.get('data_final', ''))

    pedidos_carregados = carregar_pedidos(username)
    pedidos_filtrados = []
    total_valor_pedidos = 0.0 # Inicializa o somatório

    if data_inicial and data_final:
        try:
            data_inicial_dt = datetime.strptime(data_inicial, '%d/%m/%Y').date()
            data_final_dt = datetime.strptime(data_final, '%d/%m/%Y').date()
            for pedido in pedidos_carregados:
                pedido_data_dt = datetime.strptime(pedido.data, '%d/%m/%Y').date()
                if data_inicial_dt <= pedido_data_dt <= data_final_dt:
                    pedidos_filtrados.append(pedido)
                    total_valor_pedidos += pedido.valor # Soma o valor do pedido
        except ValueError:
            # Trata erro de formato de data, pode adicionar uma mensagem de erro na UI
            pedidos_filtrados = []
    else:
        pedidos_filtrados = pedidos_carregados
        total_valor_pedidos = sum(pedido.valor for pedido in pedidos_carregados) # Soma todos se não houver filtro

    # return render_template('pedidos.html', username=username, pedidos=pedidos_filtrados, data_inicial=data_inicial, data_final=data_final)
    # Passa o total formatado para o template
    return render_template('pedidos.html', username=username, pedidos=pedidos_filtrados, data_inicial=data_inicial, data_final=data_final, total_valor_pedidos_formatado=formatar_moeda_br(total_valor_pedidos))

@app.route('/atualizar_status_pedido/<int:pedido_id>', methods=['POST'])
def atualizar_status_pedido(pedido_id):
    """
    Rota para atualizar o status de um pedido.
    """
    if 'username' not in session:
        return redirect(url_for('login'))

    novo_status = request.form['status']
    
    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute(sql.SQL('UPDATE {}.pedidos SET status = %s WHERE id = %s').format(sql.Identifier('SitePedidos')), (novo_status, pedido_id))
        conn.commit()
    except Exception as e:
        print(f"Erro ao atualizar status do pedido: {e}")
        conn.rollback()
    finally:
        cur.close()
        conn.close()

    data_inicial = request.form.get('data_inicial', '')
    data_final = request.form.get('data_final', '')

    return redirect(url_for('pedidos', data_inicial=data_inicial, data_final=data_final))

@app.route('/buscar_pedidos_por_periodo', methods=['POST'])
def buscar_pedidos_por_periodo():
    """
    Rota para buscar pedidos em um período específico e exibir.
    """
    if 'username' not in session:
        return redirect(url_for('login'))
    data_inicial = request.form['data_inicial']
    data_final = request.form['data_final']
    
    pedidos_carregados = carregar_pedidos(session['username'])
    pedidos_periodo = []
    total_valor_pedidos = 0.0 # Inicializa o somatório

    try:
        data_inicial_dt = datetime.strptime(data_inicial, '%d/%m/%Y').date()
        data_final_dt = datetime.strptime(data_final, '%d/%m/%Y').date()
        # pedidos_periodo = [pedido for pedido in pedidos_carregados if datetime.strptime(pedido.data, '%d/%m/%Y').date() >= data_inicial_dt and datetime.strptime(pedido.data, '%d/%m/%Y').date() <= data_final_dt]

        for pedido in pedidos_carregados:
            pedido_data_dt = datetime.strptime(pedido.data, '%d/%m/%Y').date()
            if data_inicial_dt <= pedido_data_dt and pedido_data_dt <= data_final_dt:
                pedidos_periodo.append(pedido)
                total_valor_pedidos += pedido.valor # Soma o valor do pedido

    except ValueError:
        return "Formato de data inválido. Use o formato dd/mm/aaaa. <a href='/'>Voltar</a>"

    # return render_template('pedidos_periodo.html', username=session['username'], data_inicial=data_inicial, data_final=data_final, pedidos=pedidos_periodo)

    return render_template('pedidos_periodo.html', username=session['username'], data_inicial=data_inicial, data_final=data_final, pedidos=pedidos_periodo, total_valor_pedidos_formatado=formatar_moeda_br(total_valor_pedidos))

@app.route('/exportar_excel', methods=['POST'])
def exportar_excel():
    """
    Rota para exportar pedidos de um período para um arquivo Excel.
    """
    if 'username' not in session:
        return redirect(url_for('login'))
    
    data_inicial_str = request.form['data_inicial']
    data_final_str = request.form['data_final']

    try:
        data_inicial = datetime.strptime(data_inicial_str, '%d/%m/%Y').date()
        data_final = datetime.strptime(data_final_str, '%d/%m/%Y').date()
    except ValueError:
        return "Formato de data inválido. Use o formato dd/mm/aaaa. <a href='/'>Voltar</a>"

    username = session['username']
    pedidos_periodo = [pedido for pedido in carregar_pedidos(username) if datetime.strptime(pedido.data, '%d/%m/%Y').date() >= data_inicial and datetime.strptime(pedido.data, '%d/%m/%Y').date() <= data_final]

    data = {
        "Data": [pedido.data for pedido in pedidos_periodo],
        "Quantidade": [pedido.quantidade for pedido in pedidos_periodo],
        "Cliente": [pedido.nome_cliente for pedido in pedidos_periodo],
        "Descrição": [pedido.descricao for pedido in pedidos_periodo],
        "Destino": [pedido.destino for pedido in pedidos_periodo],
        "Desconto": [pedido.desconto for pedido in pedidos_periodo],
        "Valor": [pedido.valor for pedido in pedidos_periodo]
    }

    df = pd.DataFrame(data)
    
    # Define o nome do arquivo temporário
    nome_arquivo = f"Pedidos_{data_inicial_str.replace('/', '.')}_{data_final_str.replace('/', '.')}.xlsx".replace(' ', '')
    nome_arquivo_temporario = os.path.join(tempfile.gettempdir(), nome_arquivo)

    # Salva o DataFrame como um arquivo Excel
    df.to_excel(nome_arquivo_temporario, index=False)

    # Retorna o arquivo Excel como um anexo para download
    return send_file(nome_arquivo_temporario, as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True)



#Para acessar o site: http://localhost:5000/