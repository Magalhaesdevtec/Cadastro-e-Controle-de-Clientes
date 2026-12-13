# Cadastro-e-Controle-de-Clientes 
Habilidades em Banco de dados relacional (Microsoft EXCEL)
# Visão Geral e Objetivo
Desenvolvimento de uma solução funcional e automatizada em (Microsoft Excel) Voltada para gestão comercial, controle de recebíveis e acompanhamento de indicadores de Financeiros (KPIs). O projeto foi estruturado para garantir integridade na entrada manual de dados, eliminando erros de cálculos e visualização rápidas de status de pagamento.
# Arquitetura e Modelagem de Dados
Está base de dados foi construída seguindo boas práticas de modelagem de dados relacionais, utilizando cabeçalhos a partir da linha 6 (A6: N6)
e registros verticais a partir da linha 7, convertidos em Tabela Oficial (Ctrl + C) expansão dinâmica de formulas e realizar formatações.


Coluna = A Campo =  ID Formatação = Número Inteiro	  Regras de Negócio = Chave primária gerada automaticamente via fórmula condicional.
Coluna = B Campo = NOME	 Texto	Formatação = Texto Regras de Negócio = Identificação do cliente e gatilho para geração do ID.
Coluna = C	  Campo = DATA DE NASCIMENTO Tipagem / Formatação = Data (dd/mm/aaaa)	 Regras de Negócio = Registro cadastral.
Coluna = D	Campo = CPF	Texto	Formatação = como texto para preservar zeros à esquerda.
Coluna = E	Campo = TELEFONE	Formatação = Texto / Máscara	Regras de Negócio = Contato direto do cliente.
Coluna = F	Campo = ENDEREÇO	Formatação = Texto	Regras de Negócio = Logradouro principal.
Coluna = G	Campo = BAIRRO	Formatação = Texto	Regras de Negócio = Localidade para futura segmentação geográfica.
Coluna = H	Campo = COMPLEMENTO	Formatação = Texto	Regras de Negócio = Detalhes adicionais de endereço.
Coluna = I	Campo = PRODUTOS	Formatação = Texto	Regras de Negócio = Item ou serviço adquirido.
Coluna = J	Campo = VALOR	Formatação = Moeda (R$)	Regras de Negócio = Valor principal da operação.
Coluna = K	Campo = JUROS/MÊS	Formatação = Porcentagem (%)	Regras de Negócio = Taxa mensal aplicada (pré-formatada para evitar distorção decimal).
Coluna = L	Campo = LUCRO	Formatação = Moeda (R$)	Regras de Negócio = Retorno financeiro calculado automaticamente.
Coluna = M	Campo = SITUAÇÃO	Formatação = Lista Suspensa	Regras de Negócio = Controle de adimplência (Pago, Pendente, Atrasado).
Coluna = N	Campo = FORMAS DE PAGAMENTOS	Formatação = Lista Suspensa	Regras de Negócio = Padronização dos meios de recebimento (PIX, Cartão, Boleto, etc.).
# Formula e Lógica de Automação
Para tornar a planilha resiliente e sem poluição visual em linhas aguardando preenchimento, foram aplicadas Lógicas e Matemáticas.
Código para geração Dinâmica de ID =SE(B7="";"";TEXTO(LIN()-6;"000"))
----Apuração de Condicional de Lucro (Célula L7): Código para está aplicação = =SE(J7=""; ""J7*K7)

# Painel de Indicadores (KPIs)

Nas linhas superiores DO CABEÇALHO acima da área de dados, foi implementado um painel executivo atualizado em tempo real:
• Total de Clientes Ativos: =CONT.VALORES(B7:B1000)
• Volume Total Vendido: =SOMA(J7:J1000)
• Lucro Total Estimado: =SOMA(L7:L1000)
• Inadimplência (Pagamentos Atrasados): =CONT.SE(M7:M1000; "Atrasado")
# Governança de Dados e Experiência do Usuário (UX)
Validação de Dados: Implementação de Listas Suspensas nas colunas (Situação) e (Formas de Pagamentos) para impedir erros de digitação e garantir consistências nas formulas de contagem.
Formatação Condicional: Estas regras está automatização na coluna (SITUAÇÃO), destacando os registros VERDE (PAGO), AMARELO (PENDENTE), VERMELHO (ATRASADO), para uma tomada de decisão rápida.
Congelar Painéis: Travamento aplicado na célula C7, mantendo o cabeçalho e as colunas de identificação intactos durante a rolagem horizontal.
Ciclo de Limpeza e Buscar: Estrutura preparada para filtragem. 


# HARDSKILL
Modelagem e estruturação de bases de dados no Excel. ==
Funções lógicas, matemáticas e estatísticas (SE, LIN, SOMA, CONT.SE, CONT.VALORES). ==
Governança e integridade de dados (Validação de Dados e Tipagem). ==
Visualização de dados e UX (Formatação Condicional, KPIs e Congelamento de Painéis).



