# painel-bcb

Baixa a Selic, o IPCA e o dólar direto do Banco Central, guarda tudo em um banco SQLite e monta uma planilha do Excel com três gráficos.

![Selic, IPCA em 12 meses e dólar, de dezembro de 2023 a dezembro de 2026](docs/dados.png)

*Desenho feito com os dados que o programa baixou em 31/12/2026. Na planilha, os gráficos são do próprio Excel.*

## Como usar

Precisa de Python 3.10 ou mais novo.

```bash
git clone https://github.com/ArthurM577/painel-bcb
cd painel-bcb
pip install -r requirements.txt
python painel.py
```

Sai um arquivo `painel.xlsx` com duas abas: **Painel**, com os gráficos, e **Dados**, com um mês por linha.

| Opção | Para que serve | Padrão |
|---|---|---|
| `--anos` | Quantos anos buscar, de 1 a 9 | 3 |
| `--banco` | Onde guardar os dados | `dados.db` |
| `--saida` | Nome da planilha | `painel.xlsx` |

## O que ele cuida

- **Rodar de novo não duplica.** O mesmo dia é atualizado no banco.
- **Rede ruim.** Tenta três vezes antes de desistir.
- **Dado quebrado.** Uma linha inválida é ignorada, o resto entra.
- **IPCA em 12 meses é produto, não soma.** 1% ao mês dá 12,68% no ano. Se faltar um mês, a célula fica vazia em vez de mostrar um número errado.

Selic e dólar usam o último valor de cada mês, escolhido com uma função de janela no SQL.

## Testes

```bash
pip install pytest
python -m pytest
```

São 7 testes e nenhum precisa de internet. Eles rodam sozinhos a cada mudança no GitHub.

## De onde vêm os dados

Séries 432 (meta da Selic), 433 (IPCA) e 1 (dólar, venda) do [Sistema Gerenciador de Séries Temporais](https://www3.bcb.gov.br/sgspub/) do Banco Central. A leitura é pública, sem cadastro.

---

Projeto de estudo, escrito com um agente de IA. Licença MIT.
