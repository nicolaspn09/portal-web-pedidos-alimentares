import csv

class Pedido:
    def __init__(self, data, quantidade, nome_cliente, descricao, destino, desconto, valor):
        self.data = data
        self.quantidade = quantidade
        self.nome_cliente = nome_cliente
        self.descricao = descricao
        self.destino = destino
        self.desconto = desconto
        self.valor = valor

class SistemaLogin:
    def __init__(self):
        self.usuarios = {}
        self.pedidos = []

    def criar_usuario(self, nome_usuario, senha):
        self.usuarios[nome_usuario] = senha

    def verificar_login(self, nome_usuario, senha):
        if nome_usuario in self.usuarios and self.usuarios[nome_usuario] == senha:
            return True
        else:
            return False

    def adicionar_pedido(self, pedido):
        self.pedidos.append(pedido)

    def salvar_pedidos(self, nome_arquivo):
        with open(nome_arquivo, mode='w', newline='') as file:
            writer = csv.writer(file)
            writer.writerow(["Data", "Quantidade", "Cliente", "Descrição", "Destino", "Desconto", "Valor"])
            for pedido in self.pedidos:
                writer.writerow([pedido.data, pedido.quantidade, pedido.nome_cliente, pedido.descricao, pedido.destino, pedido.desconto, pedido.valor])

# Exemplo de uso:

sistema = SistemaLogin()
sistema.criar_usuario("master", "senha123")

def menu_master():
    print("1. Adicionar pedido")
    print("2. Salvar pedidos")
    print("3. Sair")

def menu_cliente():
    print("1. Visualizar nota fiscal")
    print("2. Visualizar boleto")
    print("3. Sair")

while True:
    nome_usuario = input("Nome de usuário: ")
    senha = input("Senha: ")

    if sistema.verificar_login(nome_usuario, senha):
        print("Login bem-sucedido!")
        if nome_usuario == "master":
            while True:
                menu_master()
                opcao = input("Escolha uma opção: ")
                if opcao == "1":
                    data = input("Data: ")
                    quantidade = int(input("Quantidade: "))
                    nome_cliente = input("Nome do cliente: ")
                    descricao = input("Descrição: ")
                    destino = input("Destino: ")
                    desconto = float(input("Desconto: "))
                    valor = float(input("Valor: "))
                    pedido = Pedido(data, quantidade, nome_cliente, descricao, destino, desconto, valor)
                    sistema.adicionar_pedido(pedido)
                elif opcao == "2":
                    nome_arquivo = input("Digite o nome do arquivo para salvar os pedidos (ex: pedidos.csv): ")
                    sistema.salvar_pedidos(nome_arquivo)
                    print("Pedidos salvos com sucesso!")
                elif opcao == "3":
                    break
                else:
                    print("Opção inválida!")
        else:
            while True:
                menu_cliente()
                opcao = input("Escolha uma opção: ")
                if opcao == "1":
                    # Aqui você implementaria a lógica para visualizar a nota fiscal do cliente
                    print("Nota fiscal do cliente")
                elif opcao == "2":
                    # Aqui você implementaria a lógica para visualizar o boleto do cliente
                    print("Boleto do cliente")
                elif opcao == "3":
                    break
                else:
                    print("Opção inválida!")
        break
    else:
        print("Nome de usuário ou senha incorretos.")
