# Portal de Relatórios

Aplicação web local para preencher um modelo Word (`.docx`) com dados de uma planilha Excel e salvar o relatório gerado na pasta escolhida pelo usuário.

## Requisitos

- Windows
- Python 3.10 ou superior
- Microsoft Word instalado
- Google Chrome ou Microsoft Edge atualizados

O gerador automatiza o Microsoft Word pelo COM; por isso, o Word precisa estar instalado no computador em que a aplicação é executada. A seleção de pasta e a gravação direta nela usam a File System Access API do navegador. A aplicação funciona em `localhost`; fora dele, é necessário HTTPS.

## Instalação

No PowerShell, a partir da pasta raiz do projeto:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install Flask pandas pywin32 openpyxl xlrd
```

Se a ativação do ambiente virtual estiver bloqueada pela política do PowerShell, execute os comandos com o interpretador do ambiente virtual diretamente:

```powershell
.\.venv\Scripts\python.exe -m pip install Flask pandas pywin32 openpyxl xlrd
```

## Como executar

Na raiz do projeto:

```powershell
python .\back-end\app.py
```

Abra [http://127.0.0.1:5500](http://127.0.0.1:5500) no Chrome ou Edge. Para encerrar, pressione `Ctrl+C` no terminal.

## Como gerar um relatório

1. Selecione o modelo Word no formato `.docx`.
2. Selecione a planilha Excel (`.xls`, `.xlsx` ou `.xlsm`).
3. Informe o nome exato da aba da planilha, por exemplo, `3. And - Cons`.
4. Selecione a pasta onde deseja salvar o resultado.
5. Clique em **Gerar relatório** e aguarde a confirmação.

O arquivo será salvo na pasta escolhida com o nome `<nome-do-modelo>_preenchido.docx`. O navegador solicitará autorização para gravar nessa pasta. O limite total dos arquivos enviados é de 50 MB.

## Formato esperado da planilha e do modelo

A aplicação lê a aba informada pulando a primeira linha e usando as colunas **L:AK**; a linha seguinte é interpretada como cabeçalho. As linhas sem dados são descartadas. Os nomes dos cabeçalhos devem corresponder aos esperados pelo gerador, incluindo maiúsculas, espaços e acentos:

- `Data de assinatura(Vigente)`
- `Prazo vigencia inicial`
- `Prazo vigencia aditado`
- `Prazo de vigencia atual`
- `data de termino vigente`
- `data assinatura (execução)`
- `Prazo Inicial excução`
- `Aditivo de Prazo execução`
- `Paralisação`
- `Prazo execução atual`
- `Data de termino execução`
- `dias executados`
- `% de Avanço`
- `Valor inicial`
- `Valor aditado`
- `Valor atual`
- `%Medido`
- `valor total medido`
- `BM`
- `Situação`
- `Valor medido`
- `Saldo`

O modelo Word deve conter os marcadores correspondentes aos dados, indexados a partir de zero. Exemplos: `<<data_assinatura_0>>`, `<<valor_contrato_0>>` e `<<situação_0>>`. Os marcadores são substituídos quando encontrados no documento.

## Estrutura do projeto

```text
.
├── Front-end/
│   ├── assets/
│   ├── index.html
│   └── style.css
└── back-end/
    ├── app.py
    ├── Auto_Relatorio.py
    └── dados_obras.py
```

- `back-end/app.py`: servidor Flask, valida os arquivos enviados e entrega o relatório gerado.
- `back-end/dados_obras.py`: leitura e formatação dos dados da planilha.
- `back-end/Auto_Relatorio.py`: substituição dos marcadores no Word usando Microsoft Word.
- `Front-end/`: interface, estilos e imagens.

## Solução de problemas

- **O navegador não permite escolher uma pasta:** use uma versão atual do Chrome ou Edge e abra a aplicação em `localhost`.
- **A aba não foi encontrada:** confira se o nome digitado é idêntico ao nome da aba, incluindo espaços e pontuação.
- **O relatório não é gerado:** confira o terminal onde o Flask está rodando. Verifique se o Microsoft Word está instalado e se os arquivos respeitam os formatos e a estrutura descritos acima.
- **Falta de pacote Python:** instale as dependências listadas na seção de instalação usando o mesmo interpretador Python usado para iniciar a aplicação.
