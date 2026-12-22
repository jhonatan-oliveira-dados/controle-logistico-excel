# Controle Logístico em Excel

Planilha demonstrativa de controle logístico — estoque, fretes e indicadores — com dashboard, fórmulas automáticas e alertas, mais o script Python que a gera.

> **Dados fictícios:** os 15 SKUs e 15 embarques são de demonstração. Nenhum dado real de empresa ou cliente é usado.

## Problema

Pequenas operações controlam estoque e frete em planilhas soltas, sem alerta de ruptura, sem custo por kg/km e sem indicador consolidado — a decisão vira achismo.

## Solução

Uma planilha única, pronta para uso, com 5 abas:

- **Instruções** — como preencher e manter;
- **Dashboard** — 6 KPIs e 2 gráficos (valor em estoque, SKUs críticos, OTIF, custo de frete);
- **Estoque** — saldo, valor imobilizado, situação automática, sugestão de reposição e alerta de itens críticos;
- **Fretes** — custo por kg, custo por km, status validado e destaque de atrasos;
- **Indicadores** — OTIF simplificado e consolidações por categoria e transportadora.

São 129 fórmulas, 5 validações de dados e formatação condicional — tudo recalcula ao preencher.

## Tecnologias

- Microsoft Excel (compatível com LibreOffice)
- Python + `openpyxl` para gerar a planilha de forma reprodutível

## Como usar

Abra `controle-logistico-demo.xlsx` e siga a aba **Instruções**. Para regenerar a planilha do zero:

```bash
pip install openpyxl
python3 criar_controle_logistico_demo.py
```

## Estrutura

```
.
├── controle-logistico-demo.xlsx      # planilha pronta
├── criar_controle_logistico_demo.py  # gerador reprodutível
├── LICENSE
└── README.md
```

## Autor

**Jhonatan Oliveira** — Supervisor de Operações Logísticas e especialista em dados (Power BI, Excel avançado e SQL). [LinkedIn](https://www.linkedin.com/in/jhonatan-oliveira-2480b0207)

## Licença

MIT — veja [LICENSE](LICENSE).
