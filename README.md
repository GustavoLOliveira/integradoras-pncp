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
- Contatos: telefone, sede e sócios vêm da BrasilAPI; e-mails vêm da CNPJá e da CNPJ.ws (e-mail cadastrado na Receita, marcado como empresa, pessoal ou provável contador). Tudo com cache de 90 dias.
- O Excel completo é baixado pelo botão **Baixar Excel** dentro do painel.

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
