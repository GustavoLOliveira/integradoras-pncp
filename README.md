# Integradoras no PNCP

Rotina semanal da BNP que descobre no PNCP as empresas que vencem licitações de
videomonitoramento, cerco eletrônico e iluminação/telegestão, e os editais abertos.

**Painel:** o endereço do GitHub Pages deste repositório. Ele pede a senha da equipe.
Tudo o que está publicado (painel e base histórica) vai **cifrado** com essa senha
(AES-256-GCM, chave PBKDF2-SHA256): sem a senha, o conteúdo é ilegível.

## Como funciona
- Toda segunda às 7h (Brasília), o GitHub Actions roda `pncp_vencedores.py --nuvem`,
  atualiza `docs/index.html` e `estado/pncp.db.enc` e faz commit.
- Para rodar na hora: aba **Actions → Rodada semanal PNCP → Run workflow**.
- Para só refazer o visual do painel (sem nova busca, ~1 min): mesmo botão, marcando **"Só refazer o painel"**.
- Contatos: telefone, sede e sócios vêm da BrasilAPI; e-mails vêm da CNPJá e da CNPJ.ws (e-mail cadastrado na Receita, marcado como empresa, pessoal ou provável contador). Telefone e sócios são atualizados a cada 90 dias; os e-mails ficam guardados sem prazo e o painel avisa quando a pesquisa passa de 90 dias, com o botão **Renovar pesquisa desse fornecedor**.
- O Excel completo é baixado pelo botão **Baixar Excel** dentro do painel.

## CRM (aba "CRM de integradoras" no painel)
Funil, responsável, próximo passo e histórico de contatos de cada integradora, compartilhados pela equipe.
Os dados ficam num banco gratuito do Supabase (sem Supabase, o CRM funciona só no navegador de cada um).

Configurar uma vez:
1. Crie uma conta e um projeto em supabase.com (plano Free).
2. No projeto: **SQL Editor → New query**, cole o conteúdo de `supabase.sql` e clique em **Run**.
3. Em **Project Settings → API Keys**, copie a **Project URL** e a chave **publishable** (ou `anon`).
4. No repositório, crie os segredos `SUPABASE_URL` e `SUPABASE_KEY` (Settings → Secrets and variables → Actions).
5. Rode o workflow com **"Só refazer o painel"** marcado.

A URL e a chave vão dentro do painel cifrado: só quem tem a senha chega ao banco. As regras do banco
permitem ler, criar e alterar, mas não apagar registros. A rodada semanal lê o CRM (etapa e responsável
vão para a aba Contatos do Excel) e os e-mails renovados no painel.

## Senha
- Fica no segredo do repositório `PAINEL_SENHA` (Settings → Secrets and variables → Actions).
- Para trocar: crie `PAINEL_SENHA_ANTIGA` com a senha atual, mude `PAINEL_SENHA` para a nova
  e rode o workflow uma vez. Depois apague `PAINEL_SENHA_ANTIGA`.

## Rodar no computador
```
pip install -r requirements.txt
python pncp_vencedores.py            # rodada completa, gera relatorios/ e Painel_Integradoras.html
python pncp_vencedores.py --conferir # confere o caso de Veranópolis/RS
```
Os termos de busca e os filtros ficam no topo de `pncp_vencedores.py`.
