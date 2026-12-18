# Como publicar o Monitor de Bioenergia

## 1. Criar o repositório no GitHub

1. Entre em github.com e clique em **+** (canto superior direito) → **New repository**.
2. **Repository name**: `monitor-bioenergia`.
3. Escolha **Public** (o Streamlit gratuito publica apps públicos sem limite) ou **Private** (o Streamlit gratuito aceita apenas um app privado por conta).
4. Não marque nenhuma opção de README, .gitignore ou licença (o projeto já tem esses arquivos).
5. Clique em **Create repository**.

## 2. Enviar os arquivos

1. Na página do repositório vazio, clique no link **uploading an existing file**.
2. Abra a pasta `monitor-bioenergia` no seu computador, selecione **todo o conteúdo dela** (arquivos e as pastas `data` e `.streamlit`) e arraste para a página.
3. Clique em **Commit changes**.
4. Confira se `app.py` e `requirements.txt` aparecem na raiz do repositório (e não dentro de uma subpasta).

Estrutura esperada no GitHub:

```
app.py
requirements.txt
README.md
COMO_PUBLICAR.md
.gitignore
.streamlit/config.toml
data/mapa_empresas.csv
data/anp/Etanol_Capacidade_2018-2020.csv
data/anp/Etanol_Capacidade_2021-2026.csv
data/valor/Valor_Economico_Lista1000_2026.xlsx
```

## 3. Publicar no Streamlit

1. Entre em **share.streamlit.io** com a sua conta do GitHub.
2. Clique em **Create app** → **Deploy a public app from GitHub**.
3. **Repository**: `seu-usuario/monitor-bioenergia` · **Branch**: `main` · **Main file path**: `app.py`.
4. Em **App URL**, escolha um endereço (ex.: `monitor-bioenergia`).
5. Clique em **Deploy**. A primeira publicação leva alguns minutos.

## 4. Atualizar depois

- **Dados da ANP**: envie o novo CSV para `data/anp/` (Add file → Upload files). Todos os CSVs da pasta são lidos.
- **Valor 1000**: envie a nova planilha para `data/valor/` com o ano no nome do arquivo.
- **Vínculos**: edite `data/mapa_empresas.csv` direto no GitHub (ícone de lápis).
- Depois de cada **Commit changes**, o app se atualiza sozinho em 1–2 minutos.

## Se der erro

Abra **Manage app** (canto inferior direito do app), veja o log e, se necessário, clique nos três pontinhos → **Reboot app**.
