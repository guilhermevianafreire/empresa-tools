# Empresa Tools

Conjunto de ferramentas para automação de processos administrativos e financeiros, agora com uma interface gráfica intuitiva.

## 1. Calcular Invoice (Timesheet)

### Objetivo
Automatizar a consolidação mensal de horas trabalhadas e atividades executadas, gerando um relatório final (Invoice) formatado em Excel. O script cruza os blocos de horários de início/fim com a lista de atividades detalhadas, calculando o valor total a ser faturado com base em uma taxa horária.

### Funcionalidades
- **Interface Gráfica**: Menu amigável para gerenciar ferramentas.
- **Validação de Dados**: Verifica automaticamente se os arquivos de entrada estão no formato correto.
- **Formatação Automática**: Gera arquivos Excel com negritos, formatos de moeda (R$), durações acumuladas e ajuste automático de largura de colunas.
- **Abertura Direta**: Opção de abrir o relatório gerado imediatamente após o processamento.

### Como Executar
1. **Instale as dependências**:
   ```bash
   pip install -r requirements.txt
   ```
2. **Inicie a aplicação**:
   ```bash
   python main.py
   ```
3. **Selecione a ferramenta**: No menu, clique em **Calcular Invoice (Timesheet)**.
4. **Informe os dados**: Digite o mês (YYYYMM) e o valor da hora (ou use os padrões sugeridos).
5. **Processar**: Clique em **Processar** e, ao final, confirme se deseja abrir o arquivo gerado.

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

O projeto utiliza uma arquitetura modular com separação entre interface (Frontend) e lógica de negócio (Backend).

- `main.py`: Interface Gráfica principal (PySide6).
- `calcular_invoice.py`: Motor de processamento e validação de dados (Backend).
- `config.json`: Arquivo de configuração para valores padrões (ex: valor_hora_padrao).
- `requirements.txt`: Lista de dependências do projeto.

#### Bibliotecas Utilizadas
- **openpyxl**: Manipulação avançada de arquivos Excel (.xlsx).
  - [Documentação openpyxl](https://openpyxl.readthedocs.io/)
- **PySide6**: Framework para interface gráfica (GUI) baseada em Qt.
  - [Documentação PySide6](https://doc.qt.io/qtforpython-6/)
- **pathlib / datetime / json**: Bibliotecas nativas do Python para manipulação de arquivos, datas e configurações.
