# ProSprint

Sistema de planejamento semanal com agenda, cartões de tarefa, autenticação de usuários e painel admin.

## Recursos

- Visão semanal (segunda a domingo) por horário.
- Criação de cartões com título, descrição, dia e faixa de horário.
- Marcação de cartões como concluídos ou reabertos.
- Exclusão de cartões.
- Painel de execução da semana com:
  - Total planejado
  - Total finalizado
  - Total pendente
  - Total de trocas na semana
  - Taxa de execução
  - Mensagem final indicando se tudo planejado foi concluído
- Login/cadastro por usuário e agenda isolada por conta.
- Área admin para gestão de usuários e reset de senha.

## Banco de dados

- Banco local em `SQLite`.
- Arquivo: `data/sprint_planner.db` (criado automaticamente).

## Como rodar

```bash
python server.py
```

Depois, abra:

`http://localhost:8000`

## Deixar online (compartilhar com equipe)

### Opção recomendada: Deploy com Docker (Render/Railway/Fly)

Este projeto já tem:

- `Dockerfile`
- `.dockerignore`
- `requirements.txt`

#### Passo a passo (Render)

1. Suba o projeto para um repositório GitHub.
2. No Render, crie um serviço `Web Service` via `Deploy from Git`.
3. Selecione o repositório do ProSprint.
4. Em ambiente, configure:
  - `PROSPRINT_ADMIN_KEY` = sua chave secreta de admin (não usar padrão em produção)
5. Deploy.
6. Compartilhe a URL pública gerada com sua equipe.

### Persistência de dados

O sistema usa SQLite (`data/sprint_planner.db`).

- Para produção, use disco persistente na plataforma escolhida.
- Sem disco persistente, dados podem ser perdidos em reinícios.

## Próximo passo recomendado para escala

Para multiusuário, próximos passos recomendados:

1. Migrar de SQLite para PostgreSQL.
2. Adicionar expiração de sessão e política de senha.
3. Habilitar HTTPS e domínio próprio.
4. Adicionar papéis/perfis de acesso por equipe.