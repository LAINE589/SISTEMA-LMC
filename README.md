# Sistema LMC – Conferência SPED Fiscal
## Como publicar no Render.com (gratuito)

### Pré-requisitos
- Conta no [GitHub](https://github.com) (gratuita)
- Conta no [Render.com](https://render.com) (gratuita)

---

## Passo 1 – Subir o projeto no GitHub

1. Acesse [github.com](https://github.com) e faça login
2. Clique em **New repository**
3. Nome: `sistema-lmc`  →  clique em **Create repository**
4. Na tela seguinte, clique em **uploading an existing file**
5. Arraste todos os arquivos desta pasta e clique em **Commit changes**

---

## Passo 2 – Publicar no Render

1. Acesse [render.com](https://render.com) e faça login
2. Clique em **New +** → **Web Service**
3. Conecte sua conta do GitHub (botão **Connect account**)
4. Selecione o repositório `sistema-lmc`
5. Preencha os campos:
   - **Name:** sistema-lmc
   - **Region:** Ohio (US East) ou qualquer um
   - **Branch:** main
   - **Runtime:** Python 3
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app --workers 4 --timeout 120`
6. Clique em **Create Web Service**
7. Aguarde o deploy (≈ 2 minutos)

O Render vai fornecer uma URL do tipo:
`https://sistema-lmc.onrender.com`

---

## Passo 3 – Configurar senhas (variáveis de ambiente)

No painel do Render, vá em **Environment** e adicione:

| Variável        | Valor sugerido   | Descrição              |
|-----------------|------------------|------------------------|
| `SECRET_KEY`    | (gerar aleatório)| Chave de segurança     |
| `SENHA_ADMIN`   | SuaSenhaForte1   | Senha do usuário admin |
| `SENHA_USER1`   | SuaSenhaForte2   | Senha do usuário1      |

> ⚠️ **Troque as senhas antes de publicar!**

---

## Adicionar mais usuários

Edite o arquivo `app.py`, na seção `USUARIOS`:

```python
USUARIOS = {
    "admin": {
        "senha_hash": generate_password_hash(os.environ.get("SENHA_ADMIN", "admin123")),
        "nome": "Administrador",
        "perfil": "admin",
    },
    "maria": {
        "senha_hash": generate_password_hash(os.environ.get("SENHA_MARIA", "senha123")),
        "nome": "Maria",
        "perfil": "user",
    },
    # Adicione quantos usuários precisar...
}
```

Adicione a variável de ambiente correspondente no Render (`SENHA_MARIA`).

---

## Usuários padrão

| Usuário   | Senha padrão | Perfil |
|-----------|-------------|--------|
| admin     | admin123    | Admin  |
| usuario1  | user123     | Usuário|

> ⚠️ Troque as senhas padrão pelas variáveis de ambiente no Render!

---

## Observações

- O plano gratuito do Render pode "dormir" após 15 minutos sem acesso.
  Na primeira visita pode demorar ~30s para acordar.
- Para acesso contínuo sem espera, considere o plano pago (US$ 7/mês).
- Os arquivos SPED são processados em memória e **não são armazenados** no servidor.
