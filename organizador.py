import win32com.client
import re

# Palavras-chave que identificam e-mails a filtrar/mover
ASSUNTOS_ALVO = [
    "PalavraChave1",
    "PalavraChave2",
    "AssuntoInternoA",
    "AssuntoInternoB",
    "DocumentoX",
    "RelatorioY",
    "AtualizaçãoZ"
    # (todos os temas sensíveis foram censurados)
]

# Palavras proibidas (usadas para excluir e-mails que não devem ser movidos)
INDEVIDO = ["TermoRestrito1", "TermoRestrito2"]

print("🔌 Conectando ao Outlook...")
outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
inbox = outlook.GetDefaultFolder(6)  # Caixa de Entrada


def garantir_pasta(pasta_base, caminho):
    pasta_atual = pasta_base
    for nome in caminho:
        existe = False
        try:
            for folder in pasta_atual.Folders:
                if folder.Name.lower() == nome.lower():
                    pasta_atual = folder
                    existe = True
                    print(f"✅ Pasta '{nome}' já existe.")
                    break
        except Exception as e:
            print(f"⚠️ Erro ao verificar pastas: {e}")

        if not existe:
            try:
                pasta_atual = pasta_atual.Folders.Add(nome)
                print(f"📁 Pasta '{nome}' criada com sucesso!")
            except Exception as e:
                print(f"❌ Erro ao criar pasta '{nome}': {e}")
                return None
    return pasta_atual


def processar_pasta(pasta, pasta_destino):
    global contador_total
    print(f"\n🔎 Verificando pasta: {pasta.Name}")

    try:
        mensagens = pasta.Items
        mensagens.Sort("[ReceivedTime]", True)

        total = mensagens.Count
        for i in range(total, 0, -1):
            msg = mensagens.Item(i)
            try:
                if msg.Class != 43:
                    continue

                assunto = msg.Subject

                if any(re.search(rf"\b{re.escape(p)}\b", assunto, re.IGNORECASE) for p in INDEVIDO):
                    continue

                if any(re.search(rf"\b{re.escape(chave)}\b", assunto, re.IGNORECASE) for chave in ASSUNTOS_ALVO):
                    print(f"➡️ Movendo: {assunto[:60]}...")
                    msg.Move(pasta_destino)
                    contador["Filtrados"] += 1
                    contador_total += 1

            except Exception as e:
                print(f"⚠️ Erro ao processar mensagem: {e}")

        for subpasta in pasta.Folders:
            if subpasta.EntryID != pasta_destino.EntryID:
                processar_pasta(subpasta, pasta_destino)

    except Exception as e:
        print(f"⚠️ Erro ao acessar {pasta.Name}: {e}")


contador = {"Filtrados": 0}
contador_total = 0

PASTA_DESTINO = ["CategoriaPrincipal", "Subcategoria"]
print(f"\n📂 Verificando/criando estrutura: {' > '.join(PASTA_DESTINO)}")
pasta_destino = garantir_pasta(inbox, PASTA_DESTINO)

if pasta_destino is None:
    print("❌ Não foi possível criar/acessar a pasta de destino.")
else:
    print(f"\n✅ Pasta de destino configurada: {pasta_destino.Name}")
    print("\n🚀 Iniciando varredura de e-mails...\n")

    processar_pasta(inbox, pasta_destino)

    print("\n" + "="*50)
    print("📊 RESUMO DA OPERAÇÃO:")
    print(f"  ✉️ Filtrados: {contador['Filtrados']} mensagens movidas")
    print(f"  📬 Total geral: {contador_total}")
    print("="*50)
