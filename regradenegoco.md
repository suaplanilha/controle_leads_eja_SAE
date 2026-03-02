Agora vamos retornar ao entendimento de ENTENDER O NEGÓCIO
Vou reescrever a regra do negócio em português claro, porque isso guia tudo.

📌 Verdade central

Lead entra

Pode ou não ter 1º contato

Após 1º contato:

vira carteira de um consultor

segue até desfecho final

Alguns estados encerram o fluxo

Outros mantêm o lead ativo

Sistema é multiusuário, com regra de visibilidade

🧩 2. SEPARAÇÃO DEFINITIVA: O QUE É DO USUÁRIO vs O QUE É DO SISTEMA

Anote isso. 

👤 O QUE O USUÁRIO PODE INFORMAR (inputs humanos)
✅ NO CADASTRO INICIAL (form simples)
Somente o que existe no momento da captação:

Pessoa
nome
telefone
email (opcional)
cpf (opcional)
Lead
polo
observação inicial
✅ check: “Contato já realizado?”
👉 Esse check não é status, é um atalho de fluxo.


✅ APÓS O CADASTRO (ações, não formulários)

O usuário não escolhe status livremente.
Ele executa ações:

📞 Registrar tentativa (não atendeu)
✅ Contato realizado
🚫 Número incorreto
⛔ Não quer mais contato
🔄 Atualizar situação comercial (avaliando, desistiu etc.)

🤖 O QUE O SISTEMA RESOLVE SOZINHO

Isso é 100% automático, sem input manual:

data_entrada
tentativas_contato
ultimo_contato_em
status_chamada_atual_id
bloqueado
usuario_responsavel
visibilidade do lead
histórico
auditoria

👉 Usuário nunca escolhe
👉 Usuário nunca digita data de contato (já temos)

🧱 4. COMO FICA O MODELO DE BANCO DE DADOS (JÁ CONSTRUIDO MANUALMENTE E ORGANIZADO)
Vou te mostrar o estado final do banco de dados.
🧍 pessoas 
id_pessoa
nome
telefone
email
cpf
criado_em

📌 leads
id_lead
id_pessoa
data_entrada
polo_id
formato_id
situacao_id
usuario_responsavel   -- NULL até 1º contato
tentativas_contato
status_chamada_atual_id
bloqueado
ultimo_contato_em
observacao

🔑 Regras importantes

usuario_responsavel = NULL → lead flutuante
após 1º contato válido → vira do consultor
bloqueado = true → some da fila

📞 historico_contatos (CORAÇÃO)
id_contato
id_lead
data_contato
acao               -- TENTATIVA | CONTATO_REALIZADO | BLOQUEIO
tentativa_numero
status_chamada_id
observacao
usuario_id

📌 Tudo que acontece entra aqui.
Sem exceção.

📊 status_chamada (CATÁLOGO)
Só lembrar: não é input de formulário.

📈 situacao_lead (RESULTADO COMERCIAL)
Isso é campo pós-contato, nunca no cadastro inicial.
Exemplos:
Avaliando
Desistiu - Financeiro
Fora de Escopo
Matriculado

🧠 5. COMO FICA O FLUXO REAL NO SISTEMA (SEM CONFUSÃO)
🟢 CADASTRO
Consultor cadastra lead:

nome
telefone
polo
observação
☑ contato já realizado?

Sistema faz:
cria pessoa
cria lead
se ❌ contato não realizado:
status = NAO_ATENDE
tentativas = 0
usuario_responsavel = NULL
se ✅ contato realizado:
status = CONTATO
tentativas = 1
usuario_responsavel = consultor logado
histórico automático

🟡 FILA DE LEADS
Cada consultor vê:
seus leads (usuario_responsavel = ele)
leads sem contato (usuario_responsavel IS NULL)
❌ Nunca vê leads de outro consultor.

🔵 AÇÕES POSSÍVEIS (botões, não dropdowns)
📞 Tentativa sem resposta
✅ Contato realizado
🚫 Número incorreto (finaliza)
⛔ Não quer mais contato (finaliza)
📊 Atualizar situação do lead

🔴 FINALIZAÇÃO
Se:
Número incorreto
Não quer mais contato
Matriculado
👉 bloqueado = true
👉 some da fila
👉 histórico preservado

🧠 6. SOBRE O MODAL DE CADASTRO
❓ Precisa adicionar mais inputs?
👉 Cadastro inicial deve ser leve e rápido.

O que você tem hoje está correto:
nome
telefone
cpf (opcional)
email (opcional)
polo
☑ contato já realizado
observação

Todo o resto:
é ação
é fluxo
é sistema

🧠 7.
usar contador automático
“Com contato” → CONTATO
NAO_ATENDE + tentativas = N
Definir usuario_responsavel corretamente primeiro contato define dono

🧠 8. FRASE FINAL (GUARDA ESSA)

Usuário executa ações.
Sistema decide estados.

Quando você respeita isso:
UI simplifica
banco normaliza
erro humano despenca
sistema escala

Próximos passos
Você, IA, deverá, traduzir essa regra de negocio e antes de codar, elaborar perguntas e respostar para avaliarmos se tudo se encaixa. 

abaixo as tabelas na planilha formadas, para indexação corretas sem erros: 

usuários/ 
ID	Nome	Email	Telefone	Perfil	Status	Senha Hash	Data Criacao	Ultimo Acesso

pessoas
id_pessoa	nome	telefone	email	cpf	criado em

leads
id_lead	id_pessoa	data_entrada	polo_id	formato_id	situacao_id	usuario_responsavel	tentativas_contato	status_chamada_atual_id	bloqueado	ultimo_contato_em	observação

historico_contatos
id_contato	id_lead	data_contato	acao 	tentativa_numero	status_chamada_id	usuario_id

polo
id	polo
1	Barra da Tijuca
2	Macaé
3	São João de Meriti
4	On line
5	Rio De janeiro
6	Brasil
7	São Paulo

futuramente teremos que criar novas tabelas auxiliares para gestão do admin, para incluir, excluir, editar por exemplo os polos. 
