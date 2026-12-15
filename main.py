from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime


class CriandoPlanilha:
    def __init__(self, titulo='Relatorio', caminho: str = 'Planilha.xlsx'):

        self.arquivo = Workbook()
        self.title = str(titulo)
        self.caminho_arquivo = caminho
        self.data = datetime.now().strftime("%d/%m/%Y")
        self.planilha_ativa = self.arquivo.active
        self.cabecalho_adicionado = False

        self.montar_cabecalho()

    def montar_cabecalho(self):
        self.planilha_ativa.merge_cells('A1:D1')
        self.planilha_ativa["A1"] = f"Relatório de {self.data}"
        self.coluna = self.planilha_ativa.append(
            ['NOME', 'IDADE', 'PROFISSAO', 'SALARIO'])
        self.cabecalho_adicionado = True

    def adicionar_linhas(self, nome, idade, profissao, salario):
        if not self.cabecalho_adicionado:
            self.montar_cabecalho()
        self.coluna = self.planilha_ativa.append(
            [nome, int(idade), profissao, int(salario)])

    def criar_planilha(self):
        self.planilha_ativa.title = self.title
        self.arquivo.save(self.caminho_arquivo)


class EstilizacaoPlanilha(CriandoPlanilha):
    def __init__(self, titulo='Relatorio', caminho='Planilha.xlsx'):
        super().__init__(titulo, caminho)

        self.config_fonte_dados = Font(
            name="Calibri",
            bold=False,
            size=12,
            color="000000"
        )

        self.config_fonte_padrao = Font(
            name="Calibri",
            bold=True,
            size=12,
            color="000000"
        )
        self.config_fonte_cabecalho = Font(
            name="Calibri",
            bold=True,
            size=16,
            color="FFFFFF"
        )

        self.config_fundo_padrao = PatternFill(
            fgColor="00B9E8",
            fill_type="solid"
        )

        self.config_alinhamento = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        lado_fino = Side(border_style="thin", color="000000")

        self.config_borda = Border(
            left=lado_fino,
            right=lado_fino,
            top=lado_fino,
            bottom=lado_fino,
        )

        self.rodar()

    def estilizacao_cabecalho(self):
        for linha in self.planilha_ativa["A1:D1"]:
            for celula in linha:
                celula.font = self.config_fonte_cabecalho
                celula.alignment = self.config_alinhamento
                celula.fill = self.config_fundo_padrao
                celula.border = self.config_borda

    def estilizacao_titulo_colunas(self):
        celulas = self.planilha_ativa
        # Estilizando so a linha 2 da planilha onde tem os titulos
        for celula in celulas[2]:
            celula.font = self.config_fonte_padrao
            celula.alignment = self.config_alinhamento
            celula.border = self.config_borda
            celula.fill = self.config_fundo_padrao

    def estilizacao_dimensoes(self):
        # Estou definindo a largura das linhas ou a dimeção por coluna
        self.planilha_ativa.row_dimensions[1].height = 34
        self.planilha_ativa.row_dimensions[2].height = 28

        larguras_colunas = {  # Paramento para cada coluna que vai ser aplica a suas linhas
            "A": 18,
            "B": 12,
            "C": 26,
            "D": 16,
        }
        for coluna, largura in larguras_colunas.items():
            # width largura
            self.planilha_ativa.column_dimensions[coluna].width = largura

    def estilizacao_dados(self, linha_inicial=int(3)):
        # Observação = variavel linha_inicial define a linha 3 da planilha com linha minima para começar as configurações de estilo
        if self.planilha_ativa.max_row < linha_inicial:
            return

        for linha in self.planilha_ativa.iter_rows(
            min_row=linha_inicial,  # Definindo a Linha minima
            max_row=self.planilha_ativa.max_row,  # Definindo Linha maxima
            min_col=1,  # Definindo coluna minima
            max_col=4,  # Definindo coluna maxima
        ):
            for celula in linha:
                celula.font = self.config_fonte_dados
                celula.alignment = self.config_alinhamento
                celula.border = self.config_borda
                if celula.column == 4:
                    celula.number_format = "R$ #,#0.00"

    def rodar(self):
        self.estilizacao_cabecalho()
        self.estilizacao_titulo_colunas()
        self.estilizacao_dimensoes()

    def criar_planilha(self):
        self.estilizacao_dados()
        return super().criar_planilha()


if __name__ == "__main__":

    registro = [
        ("Luis", 20, "Desenvolvedor", 3000),
        ("Lucas", 50, "Supervisor", 6000),
        ("Renato", 48, "Desenvolvedor Sênior", 5200),
        ("Mariana Costa", 29, "Analista de Dados", 4500),
        ("Carlos Eduardo", 35, "Gerente de Projetos", 7800),
        ("Fernanda Lima", 26, "Designer UI/UX", 3900),
        ("Gabriel Souza", 22, "Suporte Técnico", 2400),
        ("Patrícia Alves", 41, "Coordenadora de TI", 6800),
        ("Rafael Mendes", 31, "Engenheiro de Software", 6200),
        ("Juliana Rocha", 27, "Analista de Qualidade", 4100),
        ("Bruno Ferreira", 38, "Administrador de Redes", 5100),
        ("Camila Santos", 24, "Desenvolvedora Júnior", 3200),
        ("Diego Oliveira", 33, "Especialista em Segurança", 7200),
        ("Aline Pereira", 30, "Product Owner", 5900),
        ("Thiago Martins", 44, "Arquiteto de Soluções", 8900),
        ("Beatriz Gomes", 25, "Analista de Suporte", 2900),
        ("Rodrigo Silva", 36, "Scrum Master", 6400),
        ("Larissa Ribeiro", 28, "Analista de Sistemas", 4700),
        ("Gustavo Nunes", 21, "Estagiário de TI", 1600),
        ("Vanessa Barbosa", 39, "Diretora de Operações", 9500),
    ]

    planilha = EstilizacaoPlanilha(
        titulo="Relatorio", caminho="Planilha.xlsx")

    for nome, idade, profissao, salario in registro:
        planilha.adicionar_linhas(nome, idade, profissao, salario)

    planilha.criar_planilha()
