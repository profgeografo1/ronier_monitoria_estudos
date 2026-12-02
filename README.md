# ronier_monitoria_estudos
Ronier - Registro de Monitoria de Estudos

Registro para organização de monitoria de estudos baseado iniciamento em uma aplicação WebApp básica com script, mas portada para Python e SQLite não fazendo-se necessário depender de planilhas externas.

1. Como adicionar turmas e monitores (Pelo Painel Admin)
Na tela Visão do Aluno, o seletor de Turma do Monitor é preenchido automaticamente com todas as turmas únicas que possuem pelo menos um monitor ativo cadastrado no banco.

Para cadastrar novos monitores e criar novas turmas:

Acesse a aba 🔐 Área Admin no topo do sistema e entre com o seu PIN.

Clique na sub-aba ⚙️ Manutenção de Alunos.

No quadro ➕ Cadastrar Novo Monitor(a), preencha o Nome completo do monitor e digite o nome da Turma (por exemplo: 1º Ano A, 2º Ano B ou Turma 301).

Clique em Salvar no Cadastro de Monitores.

Assim que você salva, a nova turma passa a aparecer imediatamente no menu suspenso da Visão do Aluno, vinculada àquele monitor. Se você quiser desativar uma turma inteira temporariamente sem apagar o histórico, basta clicar em Desativar ao lado dos monitores daquela turma.

2. Como importar uma planilha pronta (Cadastro em lote)
Se você já tem dezenas de monitores e turmas em uma planilha do Google Sheets ou Excel e não quer digitar um por um no painel, há duas formas de fazer a carga inicial direto no painel web do Turso (turso.tech):

Acesse seu banco de dados no site turso.tech e abra a aba SQL Editor (ou Data / Shell no navegador).

Execute um comando INSERT em lote com os dados da sua planilha:

SQL
INSERT INTO monitores (nome, turma, ativo) VALUES
('Ana Clara Silva', '1º Ano A', 'Sim'),
('Bruno Oliveira', '1º Ano A', 'Sim'),
('Carla Mendes', '2º Ano B', 'Sim'),
('Diego Santos', '3º Ano C', 'Sim');
