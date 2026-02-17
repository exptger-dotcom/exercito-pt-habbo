# Exército Português (Habbo) — Sistema básico

## O que faz
- Registro de novos militares
- Promoção de militares (patentes)
- Demissões
- Histórico militar (tudo fica registrado)
- Reconhecimentos
- Relatório de Aulas
- Autenticação (apenas Oficiais entram)

> Brigadier-General (Brigadeiro-General) **não existe** aqui, conforme pedido.

## Como rodar (Windows / Linux / Mac)

1) Instale Python 3.10+  
2) Abra um terminal na pasta do projeto e rode:

```bash
pip install -r requirements.txt
python app.py
```

3) Abra no navegador:
- http://localhost:5000

## Primeiro acesso
- Usuário: `admin`
- Senha: `admin123`

Depois que entrar, vá em **Usuários** e:
- crie outras contas
- troque a senha do admin

## Banco de dados
Por padrão fica em `habbo_exercito.db` na mesma pasta.

Você pode mudar via variável de ambiente, por exemplo:
```bash
set HABBO_DB=sqlite:///meu_banco.db
```

## Segurança (rápido e direto)
- Troque a chave `HABBO_SECRET_KEY` antes de publicar
- Não publique com `debug=True` em produção

## Novidades (pedidas)
- Página pública de consulta: `/publico`
- Permissões:
  - Demitir: apenas **Coronel+**
  - Promoção: conforme tabela (mapeada em `PROMOTION_CAPS`)
- Exportar relatórios:
  - PDF: `/relatorios/export/pdf`
  - Excel: `/relatorios/export/xlsx`
- Exportar ficha (PDF): dentro da ficha do militar (botão) ou `/militares/<id>/export/pdf`


## Deploy no Render (site público)
### Importante sobre banco de dados
- SQLite em hospedagem costuma **não persistir** bem (pode resetar ao reiniciar).
- Recomendado: usar **PostgreSQL do Render** e setar `HABBO_DB` com a URL do Postgres.

### Passo a passo (simples)
1) Suba este projeto no GitHub
2) No Render: New → **Web Service** → conecte o repositório
3) Configure:
- Build Command:
  ```bash
  pip install -r requirements.txt
  ```
- Start Command:
  ```bash
  gunicorn app:app
  ```
4) Em Environment Variables (Render):
- `HABBO_SECRET_KEY` = uma senha forte
- `HABBO_DB` = sua DATABASE_URL (Postgres do Render)  **(recomendado)**

### Rotas públicas
- Consulta pública: `/publico`
