# Raiz — Finanças Pessoais

> Painel web para organizar ganhos, acompanhar despesas e visualizar a evolução da sua reserva e das suas metas financeiras.

O **Raiz** é uma aplicação simples e responsiva, feita para ajudar no planejamento financeiro mensal. Cadastre seus ganhos e despesas, acompanhe quanto sobra no mês e registre seus aportes em um só lugar.

## Recursos

- **Dashboard financeiro:** visão geral de receitas, despesas, sobra mensal e comprometimento da renda.
- **Ganhos e benefícios:** edição de salário, benefícios, rendas adicionais e entradas extraordinárias.
- **Gerenciamento de gastos:** cadastro, edição, exclusão, categorização e acompanhamento de status dos lançamentos.
- **Revisão de gastos:** o Dashboard sinaliza Uber, 99, iFood, restaurantes e compras abaixo de R$ 30, com uma simulação ajustável de redução. Os sinais são calculados pela descrição e pelo valor e servem como apoio à decisão.
- **Importação de gastos:** leitura de arquivos Excel (`.xlsx`, `.xls`, `.xlsm`, `.ods`), CSV e PDFs com texto selecionável. A prévia contém apenas Data, Descrição/estabelecimento, Parcela e Valor (R$); totais, pagamentos e juros são ignorados. Faturas PDF são agrupadas no mês de vencimento; o painel registra a identificação do arquivo localmente para evitar reimportação e direciona para o mês correspondente. Cada arquivo pode ter até 25 MB; PDFs processam até 50 páginas por arquivo.
- **Reserva financeira:** registro de aportes mensais e acompanhamento do saldo acumulado.
- **Metas e lazer:** planejamento de aportes para objetivos e distribuição da sobra mensal.
- **Histórico mensal:** consulta e comparação dos registros por período.
- **Exportação:** download do resumo financeiro em CSV e backup completo em JSON, com opção de restauração.
- **Tema escuro:** interface com paleta em preto, roxo e azul, adaptável a diferentes tamanhos de tela.

## Publicar no GitHub Pages

O Raiz é um site estático e pode ser publicado sem instalar dependências ou executar comandos no terminal.

1. Crie um repositório no GitHub.
2. Envie os arquivos desta pasta para a raiz do repositório (`index.html`, `app.js` e `styles.css`).
3. No repositório, abra **Settings → Pages**.
4. Em **Build and deployment**, escolha **Deploy from a branch**.
5. Selecione a branch `main` e a pasta `/ (root)`, depois salve.
6. Quando a publicação terminar, abra o endereço indicado pelo GitHub Pages.

## Armazenamento e privacidade

Os dados são armazenados localmente no navegador por meio de `localStorage`. Eles não são enviados a um servidor e cada navegador mantém seu próprio histórico. Arquivos importados também são processados no navegador; a leitura de planilhas e PDFs carrega bibliotecas públicas de CDN e requer conexão com a internet no momento da importação.

Isso significa que os dados ficam associados ao navegador, ao perfil e ao endereço do site utilizados. Eles não são compartilhados entre dispositivos nem sincronizados entre pessoas. Limpar os dados do navegador pode apagá-los. Para guardar uma cópia ou transferir o histórico, use **Baixar backup JSON** e **Restaurar backup JSON**.

Em dispositivos compartilhados, cada pessoa deve usar um perfil de navegador separado para manter os dados isolados.

## Executar localmente

Abra o arquivo `index.html` em um navegador moderno. Para uma experiência mais consistente, publique o projeto no GitHub Pages e acesse o endereço HTTPS gerado. Importar planilhas e PDFs requer conexão à internet para carregar as bibliotecas de leitura. PDFs digitalizados como imagens não contêm texto selecionável e precisam de OCR; revise sempre a prévia antes de adicionar os gastos.

## Tecnologias

- HTML
- CSS
- JavaScript
- LocalStorage API

## Estrutura do projeto

```text
├── index.html   # Estrutura da aplicação
├── styles.css   # Estilos, responsividade e temas
├── imports.css  # Estilos da importação e prévia
├── app.js       # Telas, cálculos, gráficos e persistência local
├── importers.js # Leitura local de planilhas, CSV e PDFs
└── README.md    # Documentação do projeto
```

## Aviso

O Raiz é uma ferramenta de organização e simulação. Os valores e projeções dependem dos dados informados pela pessoa usuária e não substituem orientação financeira profissional.
