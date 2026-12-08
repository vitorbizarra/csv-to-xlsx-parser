# CSV → XLSX

Preenche uma planilha modelo (.xlsx) com os dados de um CSV. App desktop para Windows (janela própria, via pywebview). Uso local.

## Rodar

```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
.\.venv\Scripts\python app.py            # janela própria
.\.venv\Scripts\python app.py --browser  # no navegador
```

## Gerar o programa (.exe)

Dê dois cliques em `build.bat`. Ele cria `dist\CSV-para-XLSX.exe`, um arquivo só que roda no Windows 10/11 sem precisar de Python. É esse arquivo que você envia.

Quem usa só dá dois cliques no `.exe` e o app abre numa janela. Fechar a janela encerra o programa. O botão de download abre o "Salvar como" do Windows.

A janela usa o Microsoft Edge WebView2, que já vem no Windows 10/11 atualizado. Se faltar, dá para instalar pelo site da Microsoft ("WebView2 Runtime").

## Como funciona

1. **Arquivos**: envie o CSV (a base) e o XLSX (o modelo).
2. **Mapear colunas**: para cada coluna do modelo, escolha de qual coluna do CSV vêm os dados. Colunas com o mesmo nome já vêm sugeridas. Dá para trocar a aba, a linha do cabeçalho e a linha onde a escrita começa.
3. **Prévia e download**: mostra a planilha preenchida (até 100 linhas) e baixa o `<modelo>_preenchido.xlsx`.

## Detalhes

- Separador (`,` `;` tab `|`) e codificação (UTF-8 / Windows-1252) do CSV são detectados sozinhos.
- O estilo da primeira linha de dados do modelo (formato de número, fonte, bordas) é copiado para as linhas seguintes.
- "Converter números" transforma `10`, `3.5`, `1.234,50` em números. Valores com zero à esquerda ou com mais de 10 dígitos (CPF, CEP, telefone) ficam como texto.
- O openpyxl não preserva imagens e gráficos do modelo no arquivo gerado.
