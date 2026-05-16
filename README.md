# Empresa Tools

Conjunto de ferramentas para automação de processos administrativos e financeiros.

## 1. Calcular Invoice (Timesheet)

### Objetivo
Automatizar a consolidação mensal de horas trabalhadas e atividades executadas, gerando um relatório final (Invoice) formatado em Excel. O script cruza os blocos de horários de início/fim com a lista de atividades detalhadas, calculando o valor total a ser faturado com base em uma taxa horária.

### Como Executar
1. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   ```
2. Execute o menu principal:
   ```bash
   python main.py
   ```
3. Escolha a opção **1** (Calcular Invoice).
4. Siga as instruções no terminal para informar o mês e o valor da hora.

### Formato dos Arquivos Esperado (.xlsx)

Os arquivos devem ser colocados em `timesheet/YYYYMM/fontes/`.

#### fonte_1.xlsx (Blocos de Horários)
Deve conter os seguintes cabeçalhos na primeira linha:
- **Coluna A**: Data
- **Coluna B**: Hora de Início
- **Coluna C**: Hora de Término
- **Coluna D**: Duração
- **Coluna E**: Duração Real
- **Coluna F**: Projeto
- **Coluna G**: Descrição (Opcional)

#### fonte_2.xlsx (Atividades Detalhadas)
Deve conter os seguintes cabeçalhos na primeira linha:
- **Coluna A**: Id_Tarefa
- **Coluna B**: Entrada
- **Coluna C**: Descrição
- **Coluna D**: Data_Inicio (Formato: `DD/MM/YYYY - HH:MM:SS`)
- **Coluna E**: Data_Fim
- **Coluna F**: Tempo

### Arquitetura do Projeto

O projeto é estruturado de forma modular para permitir a adição de novas ferramentas no futuro.

- `main.py`: Ponto de entrada com menu interativo.
- `calcular_invoice.py`: Lógica principal de processamento de timesheet.
- `config.json`: Configurações globais (ex: valor da hora padrão).
- `requirements.txt`: Lista de dependências externas.

#### Bibliotecas Utilizadas
- **openpyxl**: Manipulação de arquivos Excel (.xlsx).
  - [Documentação openpyxl](https://openpyxl.readthedocs.io/)
- **datetime**: Manipulação de datas e cálculos de tempo (Nativo).
- **json**: Leitura de arquivos de configuração (Nativo).
- **pathlib**: Manipulação de caminhos de arquivos e diretórios (Nativo).
- **os/sys**: Interação com o sistema operacional (Nativo).
