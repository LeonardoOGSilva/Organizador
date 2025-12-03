📬 Organizador Automático de E-mails (Outlook + Python)

Este projeto é um script em Python que se integra ao Microsoft Outlook para automatizar o processo de varredura, filtragem e movimentação de e-mails conforme palavras-chave definidas.

O objetivo é manter a caixa de entrada organizada, conforme regras personalizadas.

🚀 Funcionalidades

Conecta automaticamente ao Outlook via win32com.

Lê todas as pastas e subpastas a partir da Caixa de Entrada.

Verifica o assunto de cada e-mail.

Move mensagens que contenham palavras-chave pré-definidas.

Ignora mensagens com termos restritos.

Organiza tudo dentro de uma estrutura de pastas criada automaticamente.

Gera relatório final com o número de e-mails movidos.

📁 Estrutura das Pastas

O script cria ou valida uma árvore de pastas como:

CategoriaPrincipal/
└── Subcategoria/


Você pode alterar os nomes em:

PASTA_DESTINO = ["CategoriaPrincipal", "Subcategoria"]

🧠 Como funciona a filtragem

O script usa:

✔ Lista de palavras-chave permitidas

E-mails contendo qualquer item de ASSUNTOS_ALVO são movidos.

❌ Lista de termos proibidos

Se o assunto contiver algo de INDEVIDO, o e-mail é ignorado.

🛠 Requisitos

Python 3.8+

Windows

Microsoft Outlook instalado

Biblioteca:

pip install pywin32

▶️ Como executar

Abra o PowerShell ou CMD.

Navegue até o diretório do script.

Execute:

python organizador.py


Certifique-se de que o Outlook esteja fechado ou aberto — ambos funcionam.

🔐 Privacidade e Segurança

Este README e o código fornecido foram censurados para remover quaisquer dados sensíveis, incluindo:

nomes de bancos,

empresas,

assuntos internos,

documentos confidenciais.

Substitua os placeholders por suas palavras-chave reais antes de usar.

📊 Saída esperada

Ao final da execução, você verá algo como:

📊 RESUMO DA OPERAÇÃO:
  ✉️ Filtrados: 42 mensagens movidas
  📬 Total geral: 42

📄 Licença

Uso interno ou pessoal. Adapte conforme necessário.
