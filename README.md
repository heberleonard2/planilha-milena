# Medições

Aplicação Astro e React com Ant Design para conferir folhas e gerar medições XLSX.

## Executar

Requer Node.js 22.12 ou superior.

```bash
npm install
npm run dev
```

Abra http://localhost:4321.

```bash
npm test
npm run build
npm run preview
```

Os testes de integração usam a folha local `tests/fixtures/folha-prefeitura.xlsx`.
Copie o arquivo de exemplo autorizado para esse caminho antes de executar
`npm test`. Folhas de pagamento e arquivos gerados ficam fora do Git.

## Uso

1. Selecione a folha de pagamento e, se quiser corrigir medições, envie os modelos correspondentes. É possível selecionar vários arquivos ou um arquivo com várias abas de medição.
2. Clique em **Processar**.
3. Confira a grade da planilha. As células alteradas aparecem em amarelo. Selecione uma célula para ver o valor anterior, o novo e o motivo. Use a busca ou as setas para localizar alterações.
4. Abra **Dados da medição e vínculos** para ajustar datas, número ou associações quando necessário.
5. Baixe a folha corrigida e as medições pela seleção correspondente. Um modelo com várias abas é baixado em um único XLSX, com as abas corrigidas. As medições ficam disponíveis somente quando um modelo é enviado.

A tela abre vazia. Os arquivos selecionados ficam em memória durante a sessão. Recarregar a página ou iniciar um novo processamento limpa o estado. A aplicação não utiliza armazenamento local.

## Regras e limites

- Os cabeçalhos identificam as colunas de horas, tarifas e valores. A posição das colunas e a quantidade de itens da medição podem variar.
- Linhas vazias na tabela de funcionários são removidas. Linhas sem nome que contenham dados de entrada exigem revisão.
- Itens com nome e sem horas normais ou extras, inclusive quando ambas são zero, também são removidos.
- O responsável e o cargo da medição enviada são preservados, salvo edição manual.
- Horas extras vazias recebem zero. Somatórios e fórmulas aritméticas ou SUM são conferidos e recalculados.
- O mês do nome da folha tem prioridade quando identificado. Caso contrário, é usado o título da folha. O período padrão cobre o mês inteiro. O número da medição é inferido da referência do modelo e pode ser editado.
- Prefeitura é tratada como Infraestrutura. Os modelos incluídos são de Infraestrutura e Assistência Social. Para outras categorias, envie o modelo correspondente quando a estrutura contratual for diferente.
- Em Educação e nas demais categorias, as abas reconhecidas são agrupadas em uma medição. Em Saúde e Construção Civil, cada aba da folha gera uma medição própria.
- Construção Civil aceita também as colunas de diária e valor unitário. A quantidade informada é usada diretamente com a tarifa, sem conversão de unidade.
- A prévia permite alternar entre as abas da folha e as medições. Os modelos são associados pela secretaria e pela indicação de emenda. A associação pode ser ajustada na tela.
- Abas de folha sem cabeçalhos reconhecidos e referências de fórmula entre abas com remoções exigem revisão. Fórmulas não reconhecidas impedem a geração.
- As alterações são mostradas na interface. Os estilos e desenhos do arquivo original são preservados na exportação.
- Os arquivos de teste incluem uma folha fornecida pelo usuário em `tests/fixtures`. Revise os dados de exemplo antes de distribuir o projeto.

## Código

- `src/components/Dashboard.tsx` contém o fluxo de upload e resultado.
- `src/components/SpreadsheetReview.tsx` renderiza a grade e os detalhes das mudanças.
- `src/lib/layout.ts` identifica cabeçalhos e campos.
- `src/lib/process.ts` contém as regras de cálculo e geração.
- `src/lib/measurement-plans.ts` organiza os modelos e associa as medições aos grupos da folha.
- `src/lib/workbook.ts` manipula células e fórmulas do XLSX.
- `tests` verifica totais, estilos, mudanças de período e colunas deslocadas.
