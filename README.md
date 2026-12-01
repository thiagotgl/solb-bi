# BI SOLB (GitHub Pages)

Painéis de BI da SOLB no navegador, iguais às abas DASHBOARD dos 6 painéis Excel
(Agendamentos, Atendimentos, Exames, Cirurgias, Comparativo e Ligações 3CX).

## Como funciona

1. A tarefa mensal do notebook gera os painéis Excel (`Automatizado\gerar_paineis.py`).
2. `exportador/exportar_bi.py` lê só as abas tratadas dos Excel (médico, unidade, convênio,
   mês, quantidade; **sem nome, CPF ou telefone de paciente**), soma as linhas, criptografa
   com as senhas dos usuários e grava `dados.enc` aqui, depois faz commit e push.
3. O site (`index.html` = login, `painel.html` = painéis) baixa `dados.enc` e abre os dados
   no próprio navegador com o login e a senha. Sem senha o arquivo é ilegível.

Criptografia: AES-256-CBC + HMAC-SHA256; a chave de cada usuário vem de PBKDF2-SHA256
(250.000 iterações). Os usuários e senhas ficam só no `config.ini` do notebook.

## Usuários

No `config.ini` da pasta `Automatizado`, seção `[bi]`:

```ini
[bi]
pasta_paineis = C:\THIAGO\BIODATA\SOLB\RELATORIOS\Automatizado\atualizados
pasta_repositorio = C:\THIAGO\BIODATA\SOLB\RELATORIOS\solb-bi
usuarios =
    thiago:senha-forte-aqui
    outro.usuario:outra-senha
```

Depois de mudar usuários ou senhas, rode `exportador\Publicar BI SOLB.cmd` para regravar o `dados.enc`.

## Regras copiadas do Excel

- Percentuais com divisor fixo vêm das fórmulas dos campos calculados das tabelas dinâmicas
  (lidas do próprio Excel a cada exportação).
- Cartões de Ressonância/USG/Tomografia usam a mesma lista de exames marcada no Excel.
- "Média mensal" do painel de Atendimentos = média das 9 primeiras linhas de mês, como a
  fórmula `=MÉDIA(E30:E38)` da planilha.
