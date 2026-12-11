# Atualização automática do dashboard

A cada 30 minutos o GitHub confere se a **PLANILHA METAS 2026** no Google Drive
foi modificada. Se foi, ele baixa a planilha, recalcula o `dashboard.html` e
publica sozinho (commit + push). Se nada mudou, não faz nada.

Fluxo no dia a dia: alguém edita a planilha e fecha → em até ~30 min o dashboard
está atualizado. Ninguém precisa abrir o Claude nem o GitHub Desktop.

## De onde vem cada número

| Dashboard | Planilha |
|---|---|
| Metas mensais (Mínimo, Básica, Master, Mega Master) | `METAS 2026` colunas E–H |
| Realizado 2025 / 2026 por mês | `METAS 2026` colunas I e J |
| Metas e realizado por semana | `Acompanhamento` (blocos de semanas) colunas B–E e G |
| Projetado, ticket médio, deep cleans necessárias (semanas abertas) | `Schedule Semanal` colunas F, J, K e P |

- **Mês ativo** = mês da data de hoje (horário de São Paulo). Meses anteriores = fechados.
- **Semana em fechamento** = semana do mês ativo que contém a data de hoje e ainda não tem realizado.
- **Meta do período** = metas dos meses fechados + metas das semanas já lançadas do mês ativo.

## Conferências antes de publicar

O script **não publica** e deixa o dashboard como estava se:
- alguma aba, mês ou célula obrigatória estiver vazia ou com texto no lugar de número;
- a soma das semanas de um mês for diferente do realizado do mês;
- o total calculado for diferente de `METAS 2026!J20`.

Nesses casos a execução aparece com ❌ na aba **Actions** do GitHub, com a mensagem do erro.

## Configuração (uma vez só)

1. **Conta de serviço no Google Cloud**
   - Em console.cloud.google.com crie um projeto (ou use um existente).
   - Ative a **Google Drive API** (APIs e serviços → Biblioteca).
   - Em IAM → Contas de serviço, crie uma conta de serviço. Na aba *Chaves*, gere uma chave **JSON** e baixe o arquivo.
2. **Compartilhar a planilha** no Google Drive com o e-mail da conta de serviço
   (algo como `nome@projeto.iam.gserviceaccount.com`) como **Leitor**.
3. **Segredos no GitHub**: no repositório, Settings → Secrets and variables → Actions → *New repository secret*:
   - `GDRIVE_SA_JSON`: cole o conteúdo inteiro do arquivo JSON.
   - `GDRIVE_FILE_ID`: o id da planilha, que é o trecho do link entre `/d/` e `/edit`.
4. **Testar**: aba Actions → *Atualizar dashboard* → *Run workflow* (marque “Reprocessar” para forçar).

## Rodar manualmente (opcional)

```bash
pip install -r scripts/requirements.txt
python scripts/atualizar_dashboard.py "PLANILHA_METAS_2026.xlsx" --html dashboard.html
```

`--data AAAA-MM-DD` simula outra data de referência.

## Limites

- O agendamento do GitHub pode atrasar alguns minutos em horários de pico.
- O script cobre a planilha de **2026**. Para 2027, ajuste `ANO` e confirme se as abas mantêm o mesmo layout.
- Textos analíticos escritos à mão (comentários sobre desempenho) não são gerados; os textos de status (meses/semanas fechados) são.
