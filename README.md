# Monitor Setorial de Bioenergia

App em Streamlit que junta a **capacidade autorizada de produção de etanol (ANP)** e os **indicadores financeiros do Valor 1000** para ver o setor e acompanhar empresas selecionadas. Usa apenas estatística descritiva (totais, participações, mediana, quartis, concentração).

## Estrutura

```
monitor-bioenergia/
├── app.py
├── requirements.txt
├── .streamlit/config.toml
└── data/
    ├── anp/                    # CSVs do Painel Dinâmico de Produtores de Etanol (todos são lidos)
    ├── valor/                  # planilha do Valor 1000 (usa a mais recente pelo nome)
    └── mapa_empresas.csv       # vínculo empresa do Valor ↔ raiz do CNPJ na ANP
```

## Atualizar os dados

- **ANP**: baixe a nova tabela no painel da ANP e envie para `data/anp/` (mesmas colunas). Meses repetidos entre arquivos são tratados.
- **Valor 1000**: envie a nova planilha para `data/valor/` com o ano no nome (ex.: `Valor_Economico_Lista1000_2027.xlsx`), no mesmo formato.
- **Vínculos**: edite `data/mapa_empresas.csv` (uma linha por raiz de CNPJ). Vínculos “grupo – conferir” foram feitos pelo grupo econômico e devem ser validados.

## Abas

| Aba | Conteúdo |
|---|---|
| Visão setorial | Capacidade total e evolução, participação das selecionadas, capacidade por estado, concentração (CR4, CR10, HHI), porte das plantas e distribuição dos indicadores do Valor 1000 |
| Empresas selecionadas | Resumo das empresas, comparação de cada indicador com a distribuição do setor, posição por quartis, evolução da capacidade e lista de plantas |
| Dados e vínculos | Fontes, tabela de vínculos, empresas sem vínculo e downloads |
