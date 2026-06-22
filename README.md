# UnicCar - Mini ERP Financeiro

Sistema multiusuário em Flask para gestão financeira da **UnicCar Locadora de Veículos**.

## Recursos

- Importação inteligente de planilhas Excel (detecta cabeçalho automaticamente, faz merge sem perder baixas/observações)
- Cadastro manual de despesas com parcelamento automático
- Despesas recorrentes (mensal, bimestral, trimestral, semestral, anual)
- Centro de custo por placa de veículo
- Dashboard executivo com gráficos (fornecedor, categoria, veículo, evolução mensal)
- Controle multiusuário com perfis: Administrador, Financeiro, Operador, Consulta
- Auditoria completa (login, baixa, importação, etc.)
- Backup manual com download e restauração
- Preparado para PostgreSQL em produção (variável `DATABASE_URL`)
- Estrutura multiempresa pronta para expansão

## Como executar

```bash
pip install -r requirements.txt
python app.py
```

Acesse: http://localhost:5000

### Usuários padrão

| Usuário  | Senha       | Perfil        |
|----------|-------------|---------------|
| admin    | admin123    | Administrador |
| roberto  | roberto123  | Financeiro    |

## Produção

```bash
export SECRET_KEY="..."
export DATABASE_URL="postgresql://user:pass@host/db"
gunicorn -w 4 -b 0.0.0.0:8000 app:app
```

## Garantias

- **Nenhuma baixa é perdida** em novas importações (chave única por fornecedor+valor+vencimento+NF+parcela)
- **Observações preservadas** ao reimportar
- **Histórico completo** de todas as operações
