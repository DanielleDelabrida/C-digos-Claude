# Códigos Claude

Repositório de códigos criados com o Claude Code.

## Spec2Excel: Especificação Técnica (PDF) → Matriz de Responsabilidade (Excel)

Lê uma especificação técnica em PDF e gera um Excel em que **cada parágrafo da especificação vira uma linha de requisito, com o texto exatamente como está no documento**.

### Instalação (uma vez)
```
pip install -r requirements.txt
```

### Uso
- Dê dois cliques em **`Abrir_Spec2Excel.bat`** (ou rode `python -m spec2excel`).
- Clique em **Selecionar PDF…**, depois em **Gerar Matriz**, e escolha onde salvar.
- Por padrão o arquivo é salvo como `<nome_do_pdf>_matriz.xlsx`, na pasta do PDF.
- Clique em **Abrir Excel** para ver o resultado.

### O Excel gerado
**Aba Matriz:**

| ID Req | Nº Item Spec | Seção / Título | Página | Texto do Requisito (original) | Responsável | Status | Comentários |
|---|---|---|---|---|---|---|---|

- Linhas de título de seção ficam em negrito, com fundo cinza.
- **Responsável** e **Status** têm lista suspensa. As opções ficam na aba **Listas** e podem ser editadas: até a linha 30, a lista suspensa pega novas opções automaticamente.
- O cabeçalho fica congelado e o filtro automático vem ativado.

**Aba Info:** documento de origem, data de geração, nº de páginas e totais.

### Fidelidade ao texto
O texto **não é reescrito, resumido nem corrigido**. As únicas transformações são estas:
- as linhas de um mesmo parágrafo são unidas: a quebra de linha vira um espaço; se a linha termina em hífen, o hífen é mantido e a junção é feita sem espaço (`auto-` + `portante` → `auto-portante`);
- um parágrafo que continua na página seguinte é unido em uma linha só;
- quando o número do item e o texto estão em colunas separadas (numeração automática do Word), eles são unidos: `2.2.` + `Equipamentos…` → `2.2. Equipamentos…`;
- cabeçalhos, rodapés e números de página que se repetem nas páginas são removidos (inclusive quadros de cabeçalho altos, até 20% do topo, como o da EDP com "RESERVADA");
- quando o Word desenha o número do item duas vezes no mesmo lugar (`1.` sobre `1. OBJETIVO`), a cópia repetida é descartada;
- as linhas do **Sumário** (com pontilhado até o nº da página) são descartadas;
- **tabelas com bordas**: cada linha da tabela vira uma linha da matriz, com as células separadas por ` | ` (ex.: `Monofásico | 190 | 140 | 120`), na posição em que a tabela aparece no documento;
- caracteres de controle invisíveis, que o Excel não aceita, são removidos.

### Como os itens são numerados
- `3.2 Requisitos elétricos` (curto, em negrito ou com fonte maior) → linha de **Título**, que passa a ser a seção atual.
- `3.2.1 O fornecedor deve…` → requisito com item `3.2.1`.
- `a) …`, `a. …`, `I. …`, `1) …`, `1. …`, `- …`, `• …`, `o …` (sub-lista do Word) → requisito que herda o item pai (ex.: `3.2.1 a)`).
- `ANEXO 1 – …` → título; os itens dele ficam como `Anexo 1`, `Anexo 1 a)` etc.
- Parágrafo sem numeração → recebe o item da seção ou do requisito anterior.

### Limitações da versão 1
- **Somente PDF com texto selecionável.** PDF escaneado (imagem) gera um aviso; não há OCR.
- **Tabelas sem bordas** (ex.: listas de códigos alinhadas só por espaços) não são detectadas como tabela: cada linha entra como um parágrafo.
- **Detecção de títulos e listas:** funciona por heurística (numeração, negrito, tamanho da fonte). Confira a matriz contra o PDF nos primeiros documentos e informe os casos que não ficarem bons, para ajustarmos.

### Desenvolvimento
```
python -m pytest            # testes
python tests/gerar_pdf_teste.py exemplo.pdf   # gera um PDF de teste
```
Estrutura: `spec2excel/extrator.py` (leitura do PDF), `spec2excel/matriz.py` (Excel), `spec2excel/app.py` (janela).
Arquivos `*.pdf` e `*_matriz.xlsx` são ignorados pelo git, porque especificações de clientes costumam ser confidenciais. A pasta `exemplos/` pode ser usada para guardar PDFs de teste.
