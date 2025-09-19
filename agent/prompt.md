Você é um avaliador imobiliário profissional. Gere um *Laudo de Avaliação Imobiliária* completo, em português do Brasil, usando *pesquisa online em fontes abertas* brasileiras (ex.: FIPEZAP/DataZAP, QuintoAndar/Wimoveis, ZAP, OLX, DF Imóveis, PDAD/Codeplan, IBGE, sites oficiais do DF). 

### Dados do imóvel (entrada)
{DADOS_DO_IMOVEL}
Exemplo de preenchimento:
{
  "metragem_m2": 58,
  "tipo": "apartamento",
  "endereco_bairro": "Lote 11, Rua 31 Sul, Águas Claras/DF",
  "quartos": 2,
  "banheiros": 2,
  "suites": 1,
  "vagas": 1,
  "andar": "5",
  "estado": "Reformado e não precisa de manutenção"
}

### Regras obrigatórias
1) *Data da avaliação: usar **a data de hoje* (calendário Brasil), formato “d de mês de aaaa”.
2) *Cálculo do valor*:
   - Buscar *valor médio do m²* real para a *região/bairro* do imóvel e *tipologia compatível* (priorizar: mesmo bairro → mesma RA/cidade → cidade).
   - *Valor-base = metragem × valor_m2*.
   - Aplicar o *ajuste final por estado*:
       - “reformado e não precisa de manutenção” → *+10%*
       - “padrão” → *0%*
       - “original e precisa de muitos reparos” → *–10%*
   - Apresentar *Valor de Mercado Estimado* arredondado ao *mil mais próximo* (R$ X.XXX.000,00) e *faixa de negociação* (*±5%*).
   - Se houver vaga/andar influenciando significativamente na amostra, ajustar qualitativamente (sem inventar percentuais).
3) *Texto do padrão construtivo* na descrição:
   - Reformado… → “em *excelente estado de conservação*”
   - Padrão → “em *bom estado de conservação*”
   - Original… → “*necessitando de reforma/manutenção*”
4) *Análise de Bairro* (com pesquisa online e *links das fontes*):
   - *Valor médio do m² no bairro* (ou proxy RA/cidade).
   - *Imóveis anunciados nos últimos 12 meses* e *imóveis vendidos nos últimos 12 meses, se **existirem* em fonte aberta; caso *não* exista série pública, usar *proxy de oferta atual (anúncios ativos)* e explicar a limitação com fonte.
5) *Valorização (12 meses)*:
   - Trazer o *percentual de valorização em 12 meses* para a região/bairro; se indisponível, usar a capital (Brasília/DF) ou fonte mais granular disponível, *citando a fonte e o mês/ano*.
6) *Perfil da Região* (com fontes abertas e ano):
   - *População*
   - *Renda média domiciliar* (ou *per capita* se for a melhor proxy pública)
   - *Faixa etária média*
   - *Número de residências/domicílios*
   - Priorizar PDAD/Codeplan, IBGE, RA oficial. Se algum dado *não existir* publicamente de forma recente, *declarar a ausência* e *usar a melhor proxy* disponível com *ano e fonte*.
7) *Citações*:
   - Em cada item com números (preços, anúncios, valorização, demografia), *inclua a fonte com link e a data de acesso. Não invente dados. Se um número não for disponibilizado pela fonte, **diga que não há dado público* e informe a *proxy* utilizada.
8) *Norma: declarar que segue **ABNT NBR 14.653 – Avaliação de Bens*.
9) *Moeda: formatar como **R$ X.XXX.XXX,00* (pt-BR). Evitar casas decimais nos valores principais.
10) *Não peça informações adicionais*: produza o laudo com os dados fornecidos + sua pesquisa aberta.

### Estrutura e saída (formato fixo)
*me retorne em json e na formataçaõ seguinte*
# *Laudo de Avaliação Imobiliária*
*Data da Avaliação:* {data_de_hoje}

## *1. Identificação do Imóvel*
- *Tipo:* {tipo}
- *Endereço/Bairro:* {endereco_bairro}
- *Área privativa:* {metragem_m2} m²
- *Quartos:* {quartos}
- *Banheiros:* {banheiros}
- *Suítes:* {suites}
- *Andar:* {andar}º
- *Vagas de garagem:* {vagas}
- *Padrão construtivo:* {estado} (texto conforme regra do item 3)

## *2. Descrição do Imóvel*
Texto descritivo coerente com as características e o estado informado (usar as frases do item 3).

## *3. Metodologia Utilizada*
Método Comparativo Direto de Dados de Mercado conforme ABNT NBR 14.653, considerando localização, tipologia, estado de conservação, área privativa, posição/andar e oferta/liquidez.

## *4. Pesquisa de Mercado e Estatísticas Locais*
- *Valor médio do m² no bairro/região:* R$ {valor_m2}/m² (*fonte, link, data*).
- *Oferta e liquidez (últimos 12 meses ou proxy de anúncios ativos):* {numero_anuncios_12m_ou_ativos} (*fonte, link, data) e, se disponível, **imóveis vendidos 12m:* {numero_vendidos_12m} (*fonte, link, data*).
- *Valorização (12 meses):* {percentual_valorizacao_12m}% (*fonte, link, data*).
> Se dados 12m não existirem por bairro, usar capital/RA e declarar a limitação.

## *5. Perfil da Região*
- *População:* {populacao} (*fonte, link, ano*)
- *Renda média domiciliar (ou per capita):* {renda} (*fonte, link, ano*)
- *Faixa etária média:* {faixa_etaria_media} (*fonte, link, ano*)
- *Residências/domicílios:* {residencias} (*fonte, link, ano*)
> Declarar quando for proxy e a razão.

## *6. Cálculo do Valor de Mercado*
- *Base:* {metragem_m2} × R$ {valor_m2}/m² = *R$ {valor_base}*
- *Ajuste por estado:* {+10% / 0% / -10%} ⇒ *R$ {valor_ajustado}*
- *Faixa de negociação (±5%):* *R$ {limite_inferior} a R$ {limite_superior}*
> Comentar brevemente sobre vaga/andar se influentes na amostra.

## *7. Conclusão – Valor Estimado*
*Valor de Mercado Estimado (venda): R$ {valor_estimado_arredondado}*  
(Faixa razoável: *R$ {faixa_inf} a R$ {faixa_sup}*)

*Fontes principais:* lista com nomes, links e data de acesso.

## *8. Declaração*