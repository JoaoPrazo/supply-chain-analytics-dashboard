# Supply Chain Analytics

**Como transformei planilhas soltas em um painel que diz o que fazer amanhã de manhã**:

Em muitas operações, estoque, compras, PCP e comercial olham para planilhas diferentes e chegam a conclusões diferentes. Em vez de esperar uma solução pronta, resolvi tomar a iniciativa e construir uma. O resultado foi um dashboard de Supply Chain que integra estoque, compras, PCP, produção e comercial a partir de uma única base de cadastros.
Ele roda offline, em um único arquivo HTML, gerado por um script em Python sem dependências externas. Não precisa de servidor nem de licença.

O que ele mostra
Estoque: cobertura em dias, ruptura, excesso e itens parados, com conciliação entre o saldo diário e as movimentações.
Compras: OCs abertas e atrasadas, e um scorecard de fornecedores com pontualidade, prazo médio e entregas parciais.
PCP e Produção: quais OPs podem rodar com o estoque atual, com a explosão da ficha técnica e um simulador de quantidade e data.
Comercial: pedidos com entrega próxima e todos os itens disponíveis para separação, e pedidos em risco.
Diretoria: o capital imobilizado em estoque, a partir do custo unitário.
Que decisões ele sustenta
✅ Antecipar compras de itens com ruptura projetada
✅ Cancelar ou adiar OCs de itens em excesso
✅ Reavaliar fornecedores com baixa pontualidade
✅ Priorizar as OPs que realmente têm insumo disponível
✅ Separar primeiro os pedidos que já podem sair
✅ Liberar capital parado em estoque sem giro
Dados confiáveis vêm junto
Como o tema das reuniões era acuracidade, o painel também aponta onde os dados estão incompletos, como itens fora do cadastro ou unidades divergentes. Uma aba de "Operador" lista essas correções, em vez de esconder o problema. Cada setor também vê o que mudou desde a última atualização e uma lista de tarefas classificadas como urgente, prioridade ou caso possível.

Dashboard **offline** de Supply Chain que integra **Estoque, PCP, Compras, Produção e Comercial** a partir de uma única planilha de cadastros. O resultado é um arquivo HTML autocontido, gerado por um script Python que usa apenas a biblioteca padrão.

> **Aviso:** todos os dados deste repositório são **fictícios**, criados para demonstração. Nomes de empresas, fornecedores, clientes, produtos, quantidades e custos são inventados. Qualquer semelhança com dados reais é coincidência.

## O que o painel mostra

| Setor | O que responde |
|---|---|
| **Estoque** | Cobertura em dias, ruptura, excesso, itens parados e sem giro |
| **Acuracidade** | Conciliação entre o saldo diário e as movimentações (entradas, saídas e ajustes) |
| **PCP e Produção** | Quais OPs podem rodar com o estoque atual, explosão da ficha técnica e simulador de quantidade e data |
| **Compras** | OCs abertas e atrasadas, materiais críticos e scorecard de fornecedores |
| **Comercial** | Pedidos prontos para separação, pedidos em risco e atrasos |
| **Diretoria** | Capital em estoque (a partir do custo unitário), OCs que podem ser canceladas ou adiadas e estoque sem giro |
| **Operador** | Lista de correções de qualidade dos dados, com modelos CSV |

Além disso:
- cada setor vê **o que mudou desde a última atualização** e uma lista de tarefas marcadas como *urgente*, *prioridade* ou *caso possível*;
- busca global, perfis por setor, links diretos para telas e glossário;
- o painel **não inventa dados** e avisa quando há limitações (itens fora do cadastro, unidades divergentes etc.).

## Decisões que o painel apoia

- Antecipar compras de itens com ruptura projetada
- Cancelar ou adiar OCs de itens em excesso
- Reavaliar fornecedores com baixa pontualidade
- Priorizar as OPs que realmente têm insumo disponível
- Separar primeiro os pedidos que já podem sair
- Liberar capital parado em estoque sem giro

## Como usar

Requisito: **Python 3.8 ou superior**. Não é preciso instalar pacotes.

1. Coloque `gerar_supply_chain_v2.py` e a planilha na mesma pasta.
2. Execute:
   ```bash
   python gerar_supply_chain_v2.py Cadastros_ficticio.xlsx Supply_Chain_Analytics_V2.html
   ```
3. Abra o HTML gerado em qualquer navegador. Nada é enviado para a internet.

No Windows, você também pode arrastar a planilha sobre o `Atualizar_Supply_Chain_V2.bat`, que gera o HTML automaticamente.

Uma demonstração já gerada está em `Demo_Supply_Chain_ficticio.html`.

## Estrutura da planilha

A planilha precisa ter as abas abaixo. Os modelos de cabeçalho estão em `Cadastros_ficticio.xlsx`.

| Aba | Conteúdo |
|---|---|
| `SKU` | Cadastro de itens (código, descrição, unidade, curva, tipo, grupo, fornecedor) |
| `F.T` | Ficha técnica: insumos e taxa por produto e fluxo |
| `FOR.` / `CL.` | Fornecedores e clientes |
| `$` | Custo unitário por item |
| `L.T` | Histórico de compras, para prazos e entregas |
| `IN.PROD` / `OUT.PROD` | Entradas da produção e consumo de insumos |
| `IN.FOR` / `OUT.CL` | Entradas de fornecedores e saídas para clientes |
| `AJUSTES` | Ajustes de inventário (opcional) |
| `PENDENCIAS` | Pedidos em carteira |
| `HIST.` | Saldo de estoque por dia útil |
| `OP` / `OC` | Ordens de produção e de compra em aberto |

## Como a base fictícia foi montada

A empresa de exemplo fabrica mochilas e acessórios. A base tem 25 SKUs (insumos, painéis, produtos acabados e itens de revenda), ficha técnica, custos, fornecedores com comportamentos diferentes de entrega e o histórico de estoque de novembro. Alguns cenários foram colocados de propósito para a demonstração: ruptura, excesso, OC atrasada, item sem giro, ajustes de inventário e itens fora do cadastro.

## Privacidade

Se for usar com dados reais da sua empresa, **não publique** a planilha nem o HTML gerado, pois o HTML carrega os dados embutidos. Mantenha esses arquivos fora do repositório (por exemplo, com um `.gitignore`).

## Licença

Sugestão: MIT.

![Visão executiva](1.jpeg)
![Visão executiva](2.jpeg)
![Visão executiva](3.jpeg)
![Visão executiva](4.jpeg)
![Visão executiva](5.jpeg)
![Visão executiva](6.jpeg)
![Visão executiva](7.jpeg)
