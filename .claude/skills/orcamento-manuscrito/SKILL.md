---
name: orcamento-manuscrito
description: Transforma a foto de um orçamento manuscrito em orçamento formal da Império Construtora, em PDF e DOCX editável, numa única página, com logo, cabeçalho e rodapé fixos. Revisa ortografia, confere contas e sugere correções. Use sempre que o usuário enviar uma imagem de orçamento escrito à mão e pedir um orçamento, mesmo que não use a palavra "skill".
---

# Orçamento a partir de manuscrito — Império Construtora

Esta skill gera orçamentos da Império Construtora a partir de fotos de orçamentos escritos à mão. Todo orçamento sai no mesmo modelo: logo no topo, rodapé fixo e uma página só.

Os dados variáveis (cliente, data, serviços, quantidades, valores e materiais) vêm sempre da imagem. Cabeçalho, logo, rodapé, nome da empresa e telefone são fixos e não devem ser alterados sem pedido explícito.

## Fluxo

### 1. Ler a imagem
- Transcreva todos os campos: cliente, data, descrição dos serviços, unidades, quantidades, valores unitários, totais e materiais.
- Se houver palavra ilegível, use o contexto para inferir a palavra mais provável e liste essa dúvida na resposta final. Nunca invente números: se um valor não puder ser lido com segurança, pergunte antes de gerar.
- Trechos riscados não entram no orçamento. Se houver um valor riscado e outro escrito ao lado, use o último escrito e informe a troca.

### 2. Revisar (obrigatório em todo orçamento)
- **Ortografia e digitação:** corrija acentos, concordância, maiúsculas e grafia de termos técnicos. Exemplos: "dreno", "manilha", "geotêxtil", "hora máquina", "carrada", "topografia". Padronize "m" para metros, "mm" para milímetros.
- **Contas:** confira quantidade × valor unitário = valor do item, e a soma dos itens = total geral. O cálculo prevalece sobre o número escrito à mão. Se houver divergência, o script usa o cálculo e imprime um aviso, que deve ser repassado ao usuário.
- **Outros erros:** unidades incoerentes (ex.: "carrada" usada como metro), itens duplicados, quantidades que parecem trocadas ou valores fora do padrão. Não corrija sozinho esses pontos: sinalize-os.
- **Sugestões:** quando for pertinente, sugira edições, como agrupar materiais por tipo, indicar prazo de execução ou forma de pagamento. Apresente como sugestões, sem alterar o documento sem autorização.

### 3. Montar os dados
Crie um JSON com a estrutura abaixo. Use ponto como separador decimal.

```json
{
  "cliente": "Sr. Leandro",
  "data": "18/11/2026",
  "descricao_servico": "Drenagem — fornecimento de material, execução e mão de obra, incluindo hora máquina e topografia.",
  "unidade": "m",
  "quantidade": 850,
  "valor_unitario": 83.0,
  "valor_total": 70550.0,
  "materiais": ["600 m de dreno de 100 mm", "50 m de dreno de 160 mm"],
  "nome_arquivo": "Orcamento_Drenagem_Sr_Leandro"
}
```

Para mais de um serviço, use a chave `"itens"` no lugar dos campos de serviço único:

```json
"itens": [
  {"descricao": "Escavação de valas", "unidade": "m", "quantidade": 120, "valor_unitario": 25.0},
  {"descricao": "Assentamento de tubulação", "unidade": "m", "quantidade": 120, "valor_unitario": 40.0}
]
```

Campos opcionais: `materiais` (lista que vira "Materiais inclusos no valor") e `nome_arquivo`. Se o nome não for informado, o script usa `Orcamento_<Cliente>`.

### 4. Gerar os arquivos
```bash
python scripts/gerar_orcamento.py dados.json /mnt/user-data/outputs   # caminho relativo à pasta desta skill
```

O script gera dois arquivos com o mesmo conteúdo:
- `<nome>.docx`: versão editável no Word.
- `<nome>.pdf`: versão para envio, convertida do DOCX.

Depois de gerar, verifique se o PDF tem uma página só (`pdfinfo`) e renderize a página para conferir o layout. Se passar de uma página, reduza a descrição ou agrupe materiais. Não reduza fonte nem margens abaixo do padrão.

### 5. Entregar
- Apresente os dois arquivos com `present_files`.
- Na resposta, liste em poucas linhas: o que foi corrigido (ortografia, contas), as dúvidas de leitura e as sugestões de edição. Se não houve nada a corrigir, diga isso em uma frase.

## Modelo fixo (não alterar)

- **Logo:** `assets/logo.png`, no topo, centralizada, 150 mm de largura.
- **Título:** ORÇAMENTO DE SERVIÇOS.
- **Frase de abertura:** "Conforme solicitado, apresentamos proposta para execução dos serviços descritos abaixo:".
- **Colunas da tabela:** ITEM, DESCRIÇÃO DOS SERVIÇOS, UND, QTD, VALOR UNIT., VALOR.
- **Rodapé:** "Proposta válida conforme condições acordadas com o cliente."
- **Assinatura:** IMPÉRIO CONSTRUTORA, (74) 9 9148-0635.
- **Formato:** A4, margens de 20 mm laterais, uma página.
- **Cores:** azul-marinho `#1F2B4D` para títulos e destaques; cabeçalho da tabela em `#F3F5FA`.

## Regras importantes

- Nunca gere o orçamento sem antes revisar ortografia e contas.
- Nunca troque a logo, o rodapé ou os dados da empresa.
- Se a imagem estiver ilegível em um valor, pergunte antes de gerar.
- Um orçamento é sempre entregue em PDF e DOCX, salvo pedido em contrário.
- Para trocar a logo ou os dados da empresa, edite `assets/logo.png` e as constantes `EMPRESA`, `TELEFONE` e `RODAPE_VALIDADE` em `scripts/gerar_orcamento.py`.

## Dependências
`python-docx`, LibreOffice (`soffice`) para converter em PDF e `pdfinfo`/`pdftoppm` (Poppler) para conferência.
