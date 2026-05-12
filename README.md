# Análise de Inscrições — ODS Evento

Ferramenta de análise de dados da lista de inscrições exportada do Sympla. Gera um relatório em texto e uma planilha Excel com métricas de vagas, perfil dos participantes e classificação por tipo de representação.

---

## Estrutura do projeto

```
ODS_evento/
├── dados/                      ← coloque aqui a planilha exportada do Sympla
│   └── .gitkeep
├── config.py                   ← configurações: capacidades, colunas, domínios
├── inscritos.py                ← script principal de análise
├── relatorio_inscritos.txt     ← gerado ao rodar (ignorado pelo git)
├── relatorio_inscritos.xlsx    ← gerado ao rodar (ignorado pelo git)
├── .gitignore
└── README.md
```

> **Atenção:** a pasta `dados/` e os relatórios gerados estão no `.gitignore` por conterem dados pessoais dos participantes. Nunca suba esses arquivos para o repositório.

---

## Pré-requisitos

Python 3.8+ com as bibliotecas:

```bash
pip install pandas openpyxl
```

---

## Como usar

1. Exporte a lista de inscritos do Sympla em `.xlsx` ou `.csv`
2. Coloque o arquivo dentro da pasta `dados/`
3. Execute:

```bash
python inscritos.py
```

Os arquivos `relatorio_inscritos.txt` e `relatorio_inscritos.xlsx` serão criados na raiz do projeto.

---

## Capacidade por eixo

| Eixo       | Vagas |
|------------|-------|
| Eixo 1 e 5 | 40    |
| Eixo 2     | 20    |
| Eixo 3     | 20    |
| Eixo 4     | 20    |
| Eixo 6     | 20    |

---

## O que o relatório analisa

### Relatório TXT (`relatorio_inscritos.txt`)

- Total de inscritos aprovados e cancelados
- Cancelamentos por eixo
- Vagas ocupadas e disponíveis por eixo
- Tipo de Representação declarado (Poder Público / Sociedade Civil)
- Classificação por e-mail como comparativo (Governo / Sociedade Civil / Indefinido)
- Lista nominal dos inscritos com e-mail governamental

### Planilha Excel (`relatorio_inscritos.xlsx`)

| Aba | Conteúdo |
|-----|----------|
| **Resumo** | Totais gerais, vagas por eixo, tipo de representação, comparativo por e-mail, cancelados por eixo |
| **Todos os Inscritos** | Lista completa de aprovados com tipo de participante, colorida por categoria |
| **Governo** | Apenas inscritos classificados como governo pelo e-mail |
| **Sociedade Civil** | Apenas inscritos classificados como sociedade civil pelo e-mail |
| **Indefinido** | Inscritos com e-mail não classificável |
| **Cancelados** | Lista de inscrições canceladas |
| **Perfil dos Inscritos** | Distribuição por Sexo, Orientação sexual, Raça/Etnia, PCD — com tabela nominal de pessoas com deficiência e auxílio necessário |

---

## Classificação por e-mail

O script diferencia **Governo** de **Sociedade Civil** pelo domínio do e-mail:

- **Sociedade Civil:** gmail, hotmail, outlook, yahoo, icloud, protonmail, bol, uol, terra, ig, entre outros domínios públicos conhecidos
- **Governo:** qualquer domínio diferente dos acima (ex: `@prefeitura.sp.gov.br`, `@mma.gov.br`)
- **Indefinido:** e-mail ausente ou em formato inválido

Essa classificação serve como **comparativo** em relação ao campo **Tipo de Representação** preenchido pelo próprio inscrito no Sympla.

---

## Configuração

Caso o Sympla altere os nomes das colunas, edite o arquivo `config.py`:

```python
COLUNA_INGRESSO   = "Tipo de ingresso"
COLUNA_EMAIL      = "Email"
COLUNA_NOME       = "Nome"
COLUNA_SOBRENOME  = "Sobrenome"
COLUNA_PAGAMENTO  = "Estado de pagamento"
COLUNA_REPRESENTACAO = "Tipo de Representação"
```

Para adicionar domínios de e-mail à lista de sociedade civil, edite a lista `DOMINIOS_SOCIEDADE_CIVIL` no mesmo arquivo.
