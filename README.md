# Faturamento Médico 2027 — SERMEP | versão de testes

Esta versão foi preparada a partir do código original 3.21. Não substitua a aplicação de 2026. Faça uma implantação separada e utilize inicialmente uma cópia privada da planilha de 2027. Nenhuma planilha ou ambiente real foi alterado durante o desenvolvimento.

## O que mudou
- Quatro áreas: Painel inicial, Validar relatórios (upload + validação cadastral + análise + faturamento), Histórico (inclui pesquisa de médicos), Base cadastral.
- Um registro por arquivo/parte; cálculo acumulado na mesma linha do município e competência. B contém a fórmula com as parcelas; C mantém a fórmula do modelo; D:J recebem os quantitativos e médicos únicos.
- A contagem usa CRM; UF explícita distingue registros de estados diferentes, quando possível. Se o CRM não tem UF e há apenas uma UF conhecida para o número, os registros são conciliados. Se houver ambiguidade de UF ou CRM ausente/inválido, o lançamento é bloqueado. A base de referência original não é uma consulta oficial; homônimos e divergências precisam de revisão.
- Duplicidades por hash SHA-256 ou parte/unidade normalizada no mesmo município e competência. Informe a identificação completa da parte, incluindo unidade/complemento quando necessário. Não altere essa identificação entre versões corrigidas. Alterar simultaneamente conteúdo e nome da parte pode impedir o reconhecimento automático; confira o histórico.
- Administradores podem excluir ou substituir uma parte com confirmação e motivo. Remoção dos registros ativos das duas abas, gravação da auditoria e atualização dos totais em uma única operação em lote. Os arquivos municipais originais não são alterados.
- Não sobrescreve valores manuais quando a linha não corresponde ao histórico ativo. O modelo 2027 inicia vazio, sem importação do histórico 2026. Não edite B/D:J manualmente após começar a usar o sistema. A aba de exclusões guarda o resumo da movimentação, não uma cópia de todos os registros individuais.
- Conserva a leitura, auditoria cadastral e cálculos do original. A validação de divergências de valor sinaliza a diferença entre total informado e calculado nas atividades; não há validação independente de preços oficiais, pois a tabela vigente não foi fornecida. Laudos são classificados junto a exames quando identificados pela unidade de medida.

## Preparar planilha e novo Apps Script (somente teste)
1. Importe a planilha "FATURAMENTO SERVIÇOS MÉDICOS 2027 - SERMEP.xlsx" no Google Sheets como uma **nova** planilha de teste, mantendo o modelo de 12 meses. Confira se a coluna C e subtotais continuam com suas fórmulas. Não utilize o ID da planilha de 2026.
2. No Google Sheets de teste, abra Extensões > Apps Script. Copie o conteúdo de Code.gs deste pacote para o novo projeto.
3. Em Serviços do Apps Script, adicione o serviço avançado Google Sheets API. Nas propriedades do script, defina:
   - PLANILHA_2027_ID: ID da planilha de teste (parte entre /d/ e /edit na URL).
   - CHAVE_2027: uma chave secreta longa, aleatória, própria desta implantação.
   - ABA_2027: nome exato da aba principal (Planilha1 no arquivo recebido, ou o nome que você der).
4. Execute preparar2027 manualmente e autorize o novo script. Verifique as três abas criadas (HISTORICO_LANCAMENTOS, HISTORICO_MEDICOS, HISTORICO_EXCLUSOES). Não use abas antigas.
5. Implante o Apps Script como aplicativo da Web, executando como proprietário da planilha. Use acesso compatível com o servidor Streamlit e com as regras de segurança de sua organização; a chave secreta é verificada em cada ação. Não publique sem validar o controle de acesso. Copie a URL /exec da implantação nova.
6. Crie um repositório privado separado (ou uma branch separada para testes) e uma nova aplicação Streamlit apontando para app.py. Use requirements.txt. Não inclua secrets reais no repositório.
7. No Streamlit de teste, configure os Secrets conforme secrets.example.toml. Use a URL e a chave NOVAS, e cadastre uma senha individual forte para cada usuário. A aplicação anterior selecionava apenas o nome; nesta versão uma senha é obrigatória. Perfis: Administrador, Lançador e Validador. O Validador pode analisar e consultar, mas não gravar. Apenas Administrador pode excluir/substituir.
8. Teste com relatórios fictícios ou cópias desidentificadas; valide as permissões e o acesso de acordo com a política da organização. Mantenha repositório, planilha e as credenciais restritos à equipe autorizada.

## Roteiro de homologação
- Registre parte 01 e parte 02 do mesmo município/mês. Compare B com a soma das parcelas e C com a fórmula existente. Confira D:J.
- Use o mesmo CRM em ambas: J deve contá-lo uma única vez.
- Tente lançar novamente o mesmo arquivo ou parte: deve bloquear. Substitua como administrador e verifique o histórico de exclusões.
- Exclua uma parte e confirme que B, D:J e histórico ativo refletem apenas as partes restantes; a linha da aba 2027 e a fórmula C devem permanecer. Exclua a última e confira campos de entrada vazios.
- Confira o total mensal e anual, outros municípios e competências; devem permanecer corretos.
- Registre uma parcela de um município diferente e confirme que ela não sofre alteração.
- Simule edição manual na linha: o sistema deve recusar a operação até a conciliação.
- Faça backup da planilha de teste antes da homologação. Nunca teste a exclusão usando a planilha de 2026 ou uma planilha de faturamento oficial.

## Verificação realizada
Compilação Python, teste de leitura dos três exemplos anexados (sem incluir os arquivos no pacote), teste do classificador de laudo e chave CRM, verificação sintática e testes da lógica JavaScript de acumulação, exclusão, duplicidade, substituição e profissionais únicos. O ambiente de desenvolvimento não possuía Streamlit ou requests instalados; não foi feita renderização/interação do app nem chamada ao Google Sheets ou Apps Script real. Requer homologação antes de qualquer produção.
