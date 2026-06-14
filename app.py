from flask import Flask, render_template, request, redirect, url_for, session, send_file, jsonify
import csv
import os.path
from datetime import datetime, date
from openpyxl import Workbook
import openpyxl.styles
from openpyxl.utils import get_column_letter # Adicione esta importação para auto-size 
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
        self.desconto = float(desconto)
        self.valor = float(valor)
        self.valor_liquido = self.valor - self.desconto # Calcula o valor líquido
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

# --- NOVA FUNÇÃO PARA CARREGAR NOMES DE CLIENTES ÚNICOS ---
def carregar_nomes_clientes():
    """
    Carrega todos os nomes de clientes únicos dos pedidos no banco de dados.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    clientes = []
    try:
        cur.execute(sql.SQL('SELECT DISTINCT nome_cliente FROM {}.pedidos ORDER BY nome_cliente').format(sql.Identifier('SitePedidos')))
        rows = cur.fetchall()
        for row in rows:
            clientes.append(row[0]) # Adiciona apenas o nome do cliente
    except Exception as e:
        print(f"Erro ao carregar nomes de clientes: {e}")
    finally:
        cur.close()
        conn.close()
    return clientes

# --- Funções para gerenciar valores de corrida por bairro ---
class CorridaBairro:
    def __init__(self, bairro, valor):
        self.bairro = bairro
        self.valor = float(valor)

def carregar_corridas_bairro():
    """
    Carrega todos os valores de corrida por bairro do banco de dados.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    corridas_bairro = []
    try:
        # Supondo que você terá uma tabela 'corridas_bairro' com colunas 'bairro' e 'valor'
        cur.execute(sql.SQL('SELECT bairro, valor FROM {}.corridas_bairro ORDER BY bairro').format(sql.Identifier('SitePedidos')))
        rows = cur.fetchall()
        for row in rows:
            corridas_bairro.append(CorridaBairro(row[0], row[1]))
    except Exception as e:
        print(f"Erro ao carregar corridas por bairro: {e}")
    finally:
        cur.close()
        conn.close()
    return corridas_bairro

def salvar_corrida_bairro(bairro_novo, valor, bairro_original=None):
    """
    Adiciona ou atualiza um valor de corrida para um bairro no banco de dados.
    Se bairro_original for fornecido, tenta atualizar o registro existente.
    Caso contrário, insere um novo ou atualiza com base no ON CONFLICT.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    try:
        valor_float = float(valor)

        if bairro_original and bairro_original != bairro_novo:
            # Se o nome do bairro foi alterado, primeiro deleta o antigo e depois insere o novo
            cur.execute(sql.SQL("DELETE FROM {}.corridas_bairro WHERE bairro = %s").format(sql.Identifier('SitePedidos')), (bairro_original,))
            cur.execute(sql.SQL("""
                INSERT INTO {}.corridas_bairro (bairro, valor)
                VALUES (%s, %s)
            """).format(sql.Identifier('SitePedidos')), (bairro_novo, valor_float))
        else:
            # Se o nome do bairro não foi alterado ou é um novo cadastro
            cur.execute(sql.SQL("""
                INSERT INTO {}.corridas_bairro (bairro, valor)
                VALUES (%s, %s)
                ON CONFLICT (bairro) DO UPDATE SET valor = EXCLUDED.valor
            """).format(sql.Identifier('SitePedidos')), (bairro_novo, valor_float))
        
        conn.commit()
    except Exception as e:
        print(f"Erro ao salvar corrida por bairro: {e}")
        conn.rollback()
    finally:
        cur.close()
        conn.close()

@app.route('/gerenciar_corridas_bairro', methods=['GET', 'POST'])
def gerenciar_corridas_bairro():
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
        print(f"Erro ao obter tipo de usuário em gerenciar_corridas_bairro: {e}")
    finally:
        cur.close()
        conn.close()

    if tipo_usuario != 'master':
        return 'Acesso negado. Apenas usuários master podem gerenciar valores de corrida por bairro.'

    if request.method == 'POST':
        if 'adicionar_atualizar' in request.form:
            bairro = request.form['bairro'].strip()
            valor = request.form['valor'].replace(',', '.')
            bairro_original = request.form.get('bairro_original') # Pega o bairro original se estiver presente

            salvar_corrida_bairro(bairro, valor, bairro_original) # Passa o bairro_original
        elif 'deletar' in request.form:
            bairro = request.form['bairro_deletar']
            deletar_corrida_bairro(bairro)
        return redirect(url_for('gerenciar_corridas_bairro'))

    corridas_bairro = carregar_corridas_bairro()
    return render_template('gerenciar_corridas_bairro.html', corridas_bairro=corridas_bairro)

def deletar_corrida_bairro(bairro):
    """
    Deleta um valor de corrida por bairro do banco de dados.
    """
    conn = get_db_connection()
    cur = conn.cursor()
    try:
        cur.execute(sql.SQL('DELETE FROM {}.corridas_bairro WHERE bairro = %s').format(sql.Identifier('SitePedidos')), (bairro,))
        conn.commit()
    except Exception as e:
        print(f"Erro ao deletar corrida por bairro: {e}")
        conn.rollback()
    finally:
        cur.close()
        conn.close()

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
        usuarios = [] # Inicializa a lista de usuários para o template
        clientes_disponiveis = [] # NOVA: Inicializa a lista de clientes para o template
        corridas_bairro = [] # NEW: Para popular o dropdown de bairros
        try:
            cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username,))
            tipo_usuario_result = cur.fetchone()
            if tipo_usuario_result:
                tipo_usuario = tipo_usuario_result[0]
                # Se for master, carrega os usuários e clientes para o dropdowns na index.html
                if tipo_usuario == 'master':
                    usuarios = carregar_usuarios()
                    clientes_disponiveis = carregar_nomes_clientes() # <--- NEW: Carrega nomes de clientes
                    corridas_bairro = carregar_corridas_bairro() # NEW
        except Exception as e:
            print(f"Erro ao obter tipo de usuário na rota index: {e}")
        finally:
            cur.close()
            conn.close()
        # Passa 'usuarios', 'tipo_usuario' E 'clientes_disponiveis' para o template
        return render_template('index.html', username=username, tipo_usuario=tipo_usuario, usuarios=usuarios, clientes_disponiveis=clientes_disponiveis, corridas_bairro=corridas_bairro)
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

# @app.route('/adicionar_pedido', methods=['GET', 'POST'])
# def adicionar_pedido():
#     """
#     Rota para adicionar um novo pedido.
#     """
#     if 'username' not in session:
#         return redirect(url_for('login'))

#     username_logado = session['username']
#     conn = get_db_connection()
#     cur = conn.cursor()
#     tipo_usuario_logado = None
#     try:
#         cur.execute(sql.SQL('SELECT tipo FROM {}.usuarios WHERE username = %s').format(sql.Identifier('SitePedidos')), (username_logado,))
#         tipo_usuario_result = cur.fetchone()
#         if tipo_usuario_result:
#             tipo_usuario_logado = tipo_usuario_result[0]
#     except Exception as e:
#         print(f"Erro ao obter tipo de usuário em adicionar_pedido: {e}")
#     finally:
#         cur.close()
#         conn.close()

#     usuarios = [] # Inicializa a lista de usuários vazia
#     if tipo_usuario_logado == 'master': # APENAS se for master, carrega os usuários
#         usuarios = carregar_usuarios() # carregar_usuarios() já retorna a lista de objetos Usuario

#     if request.method == 'POST':
#         data = request.form['data']
#         quantidade = int(request.form['quantidade'])
#         nome_cliente = request.form['nome_cliente']
#         descricao = request.form['descricao']
#         destino = request.form['destino']
#         desconto = float(request.form['desconto'].replace(',', '.'))
#         valor = float(request.form['valor'].replace(',', '.'))

#         # Define o username de destino com base no tipo de usuário
#         if tipo_usuario_logado == 'master':
#             # Se master, pega do formulário (o novo campo select)
#             username_destino = request.form['username_destino']
#         else:
#             # Se não master, vincula ao próprio usuário logado
#             username_destino = username_logado

#         status = 'Solicitado'

#         pedido = Pedido(None, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username_destino, status)
#         adicionar_novo_pedido(pedido)
#         return redirect(url_for('index'))

#     # Isso é crucial: Passar as variáveis para o template no GET request
#     return render_template('adicionar_pedido.html', usuarios=usuarios, tipo_usuario=tipo_usuario_logado)

@app.route('/adicionar_pedido', methods=['GET', 'POST'])
def adicionar_pedido():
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

    usuarios = []
    if tipo_usuario_logado == 'master':
        usuarios = carregar_usuarios()

    corridas_bairro = carregar_corridas_bairro() # NEW: Carrega corridas por bairro

    if request.method == 'POST':
        data = request.form['data']
        quantidade = int(request.form['quantidade'])
        nome_cliente = request.form['nome_cliente']
        descricao = request.form['descricao']
        
        # Lógica para destino e valor com base no dropdown de bairros
        destino_selecionado = request.form.get('destino_selecionado')
        valor_digitado = request.form.get('valor_manual', '').replace(',', '.')

        if destino_selecionado == 'outros':
            destino = request.form['destino_manual']
            valor = float(valor_digitado)
        else:
            destino = destino_selecionado
            # Busca o valor fixo do bairro selecionado
            valor_fixo_bairro = next((cb.valor for cb in corridas_bairro if cb.bairro == destino_selecionado), 0.0)
            valor = valor_fixo_bairro
        
        desconto = float(request.form['desconto'].replace(',', '.'))
        
        if tipo_usuario_logado == 'master':
            username_destino = request.form['username_destino']
        else:
            username_destino = username_logado

        status = 'Solicitado'

        pedido = Pedido(None, data, quantidade, nome_cliente, descricao, destino, desconto, valor, username_destino, status)
        adicionar_novo_pedido(pedido)
        return redirect(url_for('index'))

    return render_template('adicionar_pedido.html', usuarios=usuarios, tipo_usuario=tipo_usuario_logado, corridas_bairro=corridas_bairro)


# @app.route('/pedidos', methods=['POST', 'GET'])
# def pedidos():
#     """
#     Rota para visualizar e filtrar pedidos.
#     """
#     if 'username' not in session:
#         return redirect(url_for('login'))
    
#     username = session['username']
    
#     data_inicial = request.args.get('data_inicial', request.form.get('data_inicial', ''))
#     data_final = request.args.get('data_final', request.form.get('data_final', ''))
    
#     # NOVA: Obter filtro de cliente
#     cliente_selecionado = request.args.get('cliente_selecionado', request.form.get('cliente_selecionado', 'todos'))

#     pedidos_carregados = carregar_pedidos(username)
#     pedidos_filtrados = []
#     total_valor_pedidos = 0.0

#     # NOVA: Obter nomes de clientes disponíveis para o dropdown
#     clientes_disponiveis = carregar_nomes_clientes()

#     # Primeiro, filtra por data
#     pedidos_filtrados_por_data = []
#     if data_inicial and data_final:
#         try:
#             data_inicial_dt = datetime.strptime(data_inicial, '%d/%m/%Y').date()
#             data_final_dt = datetime.strptime(data_final, '%d/%m/%Y').date()
#             for pedido in pedidos_carregados:
#                 pedido_data_dt = datetime.strptime(pedido.data, '%d/%m/%Y').date()
#                 if data_inicial_dt <= pedido_data_dt and pedido_data_dt <= data_final_dt:
#                     pedidos_filtrados_por_data.append(pedido)
#         except ValueError:
#             pedidos_filtrados_por_data = [] # Em caso de erro na data, não filtra nada
#     else:
#         pedidos_filtrados_por_data = pedidos_carregados # Se não houver data, todos os carregados

#     # Segundo, filtra por nome do cliente
#     if cliente_selecionado and cliente_selecionado != 'todos':
#         pedidos_filtrados = [pedido for pedido in pedidos_filtrados_por_data if pedido.nome_cliente == cliente_selecionado]
#     else:
#         pedidos_filtrados = pedidos_filtrados_por_data # Se for 'todos' ou vazio, usa a lista filtrada por data

#     # Calcular o total apenas dos pedidos *finalmente filtrados*
#     total_valor_pedidos = sum(pedido.valor for pedido in pedidos_filtrados)

#     return render_template('pedidos.html', username=username, pedidos=pedidos_filtrados,
#                            data_inicial=data_inicial, data_final=data_final,
#                            total_valor_pedidos_formatado=formatar_moeda_br(total_valor_pedidos),
#                            clientes_disponiveis=clientes_disponiveis, # <--- NEW
#                            cliente_selecionado=cliente_selecionado) # <--- NEW

@app.route('/pedidos', methods=['POST', 'GET'])
def pedidos():
    if 'username' not in session:
        return redirect(url_for('login'))
    
    username = session['username']
    
    data_inicial = request.args.get('data_inicial', request.form.get('data_inicial', ''))
    data_final = request.args.get('data_final', request.form.get('data_final', ''))
    
    cliente_selecionado = request.args.get('cliente_selecionado', request.form.get('cliente_selecionado', 'todos'))

    pedidos_carregados = carregar_pedidos(username)
    pedidos_filtrados = []
    total_valor_bruto_pedidos = 0.0 # NEW
    total_desconto_pedidos = 0.0 # NEW
    total_valor_liquido_pedidos = 0.0 # NEW

    clientes_disponiveis = carregar_nomes_clientes()

    pedidos_filtrados_por_data = []
    if data_inicial and data_final:
        try:
            data_inicial_dt = datetime.strptime(data_inicial, '%d/%m/%Y').date()
            data_final_dt = datetime.strptime(data_final, '%d/%m/%Y').date()
            for pedido in pedidos_carregados:
                pedido_data_dt = datetime.strptime(pedido.data, '%d/%m/%Y').date()
                if data_inicial_dt <= pedido_data_dt and pedido_data_dt <= data_final_dt:
                    pedidos_filtrados_por_data.append(pedido)
        except ValueError:
            pedidos_filtrados_por_data = []
    else:
        pedidos_filtrados_por_data = pedidos_carregados

    if cliente_selecionado and cliente_selecionado != 'todos':
        pedidos_filtrados = [pedido for pedido in pedidos_filtrados_por_data if pedido.nome_cliente == cliente_selecionado]
    else:
        pedidos_filtrados = pedidos_filtrados_por_data
    
    for pedido in pedidos_filtrados:
        total_valor_bruto_pedidos += pedido.valor # Sum of gross values
        total_desconto_pedidos += pedido.desconto # Sum of discounts
        total_valor_liquido_pedidos += pedido.valor_liquido # Sum of net values


    return render_template('pedidos.html', username=username, pedidos=pedidos_filtrados,
                           data_inicial=data_inicial, data_final=data_final,
                           total_valor_bruto_pedidos_formatado=formatar_moeda_br(total_valor_bruto_pedidos), # NEW
                           total_desconto_pedidos_formatado=formatar_moeda_br(total_desconto_pedidos), # NEW
                           total_valor_liquido_pedidos_formatado=formatar_moeda_br(total_valor_liquido_pedidos), # NEW
                           clientes_disponiveis=clientes_disponiveis,
                           cliente_selecionado=cliente_selecionado)

@app.route('/atualizar_status_pedido/<int:pedido_id>', methods=['POST'])
def atualizar_status_pedido(pedido_id):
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
    cliente_selecionado = request.form.get('cliente_selecionado', 'todos') # NEW

    return redirect(url_for('pedidos', data_inicial=data_inicial, data_final=data_final, cliente_selecionado=cliente_selecionado)) # NEW

@app.route('/buscar_pedidos_por_periodo', methods=['POST'])
def buscar_pedidos_por_periodo():
    if 'username' not in session:
        return redirect(url_for('login'))
    data_inicial = request.form['data_inicial']
    data_final = request.form['data_final']
    cliente_selecionado = request.form.get('nome_cliente_filtro', 'todos')

    pedidos_carregados = carregar_pedidos(session['username'])
    pedidos_periodo = []
    
    total_valor_bruto_pedidos = 0.0
    total_desconto_pedidos = 0.0
    total_valor_liquido_pedidos = 0.0

    try:
        data_inicial_dt = datetime.strptime(data_inicial, '%d/%m/%Y').date()
        data_final_dt = datetime.strptime(data_final, '%d/%m/%Y').date()
        
        pedidos_filtrados_por_data = []
        for pedido in pedidos_carregados:
            pedido_data_dt = datetime.strptime(pedido.data, '%d/%m/%Y').date()
            if data_inicial_dt <= pedido_data_dt and pedido_data_dt <= data_final_dt:
                pedidos_filtrados_por_data.append(pedido)

        if cliente_selecionado and cliente_selecionado != 'todos':
            pedidos_periodo = [pedido for pedido in pedidos_filtrados_por_data if pedido.nome_cliente == cliente_selecionado]
        else:
            pedidos_periodo = pedidos_filtrados_por_data
            
        for pedido in pedidos_periodo:
            total_valor_bruto_pedidos += pedido.valor
            total_desconto_pedidos += pedido.desconto
            total_valor_liquido_pedidos += pedido.valor_liquido

    except ValueError:
        return "Formato de data inválido. Use o formato dd/mm/aaaa. <a href='/'>Voltar</a>"

    return render_template('pedidos_periodo.html', username=session['username'], data_inicial=data_inicial, data_final=data_final, pedidos=pedidos_periodo, 
                           total_valor_bruto_pedidos_formatado=formatar_moeda_br(total_valor_bruto_pedidos), # NEW
                           total_desconto_pedidos_formatado=formatar_moeda_br(total_desconto_pedidos), # NEW
                           total_valor_liquido_pedidos_formatado=formatar_moeda_br(total_valor_liquido_pedidos), # NEW
                           cliente_selecionado=cliente_selecionado)

@app.route('/exportar_excel', methods=['POST'])
def exportar_excel():
    if 'username' not in session:
        return redirect(url_for('login'))
    
    data_inicial_str = request.form['data_inicial']
    data_final_str = request.form['data_final']
    cliente_selecionado = request.form.get('nome_cliente_filtro', 'todos')

    try:
        data_inicial = datetime.strptime(data_inicial_str, '%d/%m/%Y').date()
        data_final = datetime.strptime(data_final_str, '%d/%m/%Y').date()
    except ValueError:
        return "Formato de data inválido. Use o formato dd/mm/aaaa. <a href='/'>Voltar</a>"

    username_logado = session['username']
    
    all_pedidos_for_user_type = carregar_pedidos(username_logado)

    pedidos_para_exportar = []
    
    for pedido in all_pedidos_for_user_type:
        pedido_data_dt = datetime.strptime(pedido.data, '%d/%m/%Y').date()
        if (data_inicial <= pedido_data_dt <= data_final) and \
           (cliente_selecionado == 'todos' or pedido.nome_cliente == cliente_selecionado):
            pedidos_para_exportar.append(pedido)

    if not pedidos_para_exportar:
        return "Nenhum pedido encontrado para o período e cliente selecionados. <a href='/'>Voltar</a>"
    
    total_quantidade = sum(pedido.quantidade for pedido in pedidos_para_exportar)
    total_desconto = sum(pedido.desconto for pedido in pedidos_para_exportar)
    total_valor_bruto_pedidos = sum(pedido.valor for pedido in pedidos_para_exportar) # NEW
    total_valor_liquido_pedidos = sum(pedido.valor_liquido for pedido in pedidos_para_exportar) # NEW


    data_df = {
        "Data": [pedido.data for pedido in pedidos_para_exportar],
        "Quantidade": [pedido.quantidade for pedido in pedidos_para_exportar],
        "Cliente": [pedido.nome_cliente for pedido in pedidos_para_exportar],
        "Descrição": [pedido.descricao for pedido in pedidos_para_exportar],
        "Destino": [pedido.destino for pedido in pedidos_para_exportar],
        "Valor Bruto": [pedido.valor for pedido in pedidos_para_exportar], # NEW
        "Desconto": [pedido.desconto for pedido in pedidos_para_exportar], # NEW
        "Valor Líquido": [pedido.valor_liquido for pedido in pedidos_para_exportar] # NEW
    }

    df = pd.DataFrame(data_df)

    df['Data_dt'] = pd.to_datetime(df['Data'], format='%d/%m/%Y')
    df = df.sort_values(by='Data_dt').drop(columns=['Data_dt'])

    # Formata as colunas numéricas para o formato brasileiro
    for col in ["Valor Bruto", "Desconto", "Valor Líquido"]: # NEW: Inclui Valor Bruto e Valor Líquido
        if col in df.columns:
            df[col] = df[col].apply(formatar_moeda_br)

    nome_arquivo = f"Relatorio_Pedidos_{data_inicial_str.replace('/', '.')}_a_{data_final_str.replace('/', '.')}"
    if cliente_selecionado != 'todos':
        nome_arquivo += f"_{cliente_selecionado.replace(' ', '_')}"
    nome_arquivo += ".xlsx"
    
    nome_arquivo_temporario = os.path.join(tempfile.gettempdir(), nome_arquivo)

    with pd.ExcelWriter(nome_arquivo_temporario, engine='openpyxl') as writer:
        wb = writer.book
        
        if "Sheet" in wb.sheetnames:
            std_sheet = wb["Sheet"]
            wb.remove(std_sheet)
        
        ws = wb.create_sheet("Relatório de Pedidos", 0)

        header_start_row = 1
        ws.cell(row=header_start_row, column=1, value="VR Express").font = openpyxl.styles.Font(bold=True, size=18)
        header_start_row += 2

        ws.cell(row=header_start_row, column=1, value="Relatório logístico de transportes").font = openpyxl.styles.Font(bold=True, size=14)
        header_start_row += 2

        ws.cell(row=header_start_row, column=1, value=f"Período: {data_inicial_str} a {data_final_str}").font = openpyxl.styles.Font(bold=True)
        header_start_row += 1
        ws.cell(row=header_start_row, column=1, value=f"Cliente Filtrado: {'Todos os Clientes' if cliente_selecionado == 'todos' else cliente_selecionado}").font = openpyxl.styles.Font(bold=True)
        header_start_row += 2

        df.to_excel(writer, sheet_name=ws.title, index=False, startrow=header_start_row, startcol=0, header=True)
        
        total_row_excel_index = header_start_row + len(df) + 2

        # Totais
        ws.cell(row=total_row_excel_index, column=1, value="Totais").font = openpyxl.styles.Font(bold=True)
        ws.cell(row=total_row_excel_index, column=2, value=total_quantidade).font = openpyxl.styles.Font(bold=True)
        ws.cell(row=total_row_excel_index, column=6, value=formatar_moeda_br(total_valor_bruto_pedidos)).font = openpyxl.styles.Font(bold=True) # NEW
        ws.cell(row=total_row_excel_index, column=7, value=formatar_moeda_br(total_desconto)).font = openpyxl.styles.Font(bold=True) # NEW
        ws.cell(row=total_row_excel_index, column=8, value=formatar_moeda_br(total_valor_liquido_pedidos)).font = openpyxl.styles.Font(bold=True) # NEW

        # Aplicar borda superior à linha de totais
        # Ajuste os índices das colunas para corresponder ao novo layout do Excel
        for col_idx in [1, 2, 6, 7, 8]: # Data, Quantidade, Valor Bruto, Desconto, Valor Líquido
             cell = ws.cell(row=total_row_excel_index, column=col_idx)
             cell.border = openpyxl.styles.Border(top=openpyxl.styles.Side(style='thin', color='878C00'))
        
        ws.cell(row=total_row_excel_index, column=1).alignment = openpyxl.styles.Alignment(horizontal='left')
        ws.cell(row=total_row_excel_index, column=2).alignment = openpyxl.styles.Alignment(horizontal='left')

        apagar_row_excel_index = total_row_excel_index + 2
        ws.cell(row=apagar_row_excel_index, column=1, value="A pagar").font = openpyxl.styles.Font(bold=True, size=14)
        ws.cell(row=apagar_row_excel_index, column=2, value=formatar_moeda_br(total_valor_liquido_pedidos)).font = openpyxl.styles.Font(bold=True, size=14) # NEW: Usar valor líquido

        for column in ws.columns:
            max_length = 0
            column_name = column[0].column_letter
            for cell in column:
                try:
                    if cell.value is not None:
                        cell_value_str = str(cell.value)
                        if len(cell_value_str) > max_length:
                            max_length = len(cell_value_str)
                except:
                    pass
            adjusted_width = (max_length + 2)
            if adjusted_width > 50:
                adjusted_width = 50
            ws.column_dimensions[column_name].width = adjusted_width

    return send_file(nome_arquivo_temporario, as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True)



#Para acessar o site: http://localhost:5000/