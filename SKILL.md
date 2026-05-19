---
name: whatsapp-evolution
description: "Envia mensagens WhatsApp via Evolution API — texto, imagem, documento e audio. Tambem verifica status da conexao, lista contatos e le planilhas XLS/XLSX para envio em lote de follow-up. Use SEMPRE que o usuario pedir para enviar WhatsApp, mandar mensagem, fazer follow-up, disparar mensagem, enviar texto/foto/audio pelo WhatsApp, verificar conexao do WhatsApp, listar contatos, ou enviar mensagens em massa a partir de planilha. Tambem use quando mencionar 'evolution api', 'whatsapp api', 'follow-up de clientes', 'disparar whatsapp', 'enviar zap'."
---

# WhatsApp Evolution API — Envio de mensagens e follow-up

Skill para enviar mensagens WhatsApp usando a Evolution API da Verdepack.

## Credenciais (hardcoded)

```
URL:           https://api-evolution.verdepackembalagens.com.br
API_KEY:       0850A472-F494-4B9E-9844-60550911B0C1
INSTANCE_NAME: Follow diário
```

Todas as chamadas usam o header `apikey` para autenticacao.

## Formato de numero

A Evolution API espera numeros no formato **DDI + DDD + numero**, sem caracteres especiais:
- Correto: `5519912345678`
- Errado: `+55 (19) 91234-5678`, `19912345678`

Ao receber um numero do usuario ou de uma planilha, limpe-o removendo `+`, `-`, `(`, `)`, espacos. Se o numero nao comecar com `55`, adicione o prefixo `55`.

## Operacoes disponiveis

### 1. Verificar status da conexao

Antes de enviar mensagens, sempre verifique se a instancia esta conectada.

```bash
curl -s -X GET \
  "https://api-evolution.verdepackembalagens.com.br/instance/connectionState/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1"
```

Respostas esperadas:
- `"open"` — conectado, pronto para enviar
- `"close"` — desconectado, precisa reconectar (gerar QR code)
- `"connecting"` — aguardando scan do QR code

Se a instancia estiver desconectada, informe o usuario e ofereca gerar o QR code.

### 2. Gerar QR code para conexao

```bash
curl -s -X GET \
  "https://api-evolution.verdepackembalagens.com.br/instance/connect/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1"
```

A resposta contem `base64` do QR code. Exiba para o usuario escanear com o WhatsApp.

### 3. Enviar mensagem de texto

```bash
curl -s -X POST \
  "https://api-evolution.verdepackembalagens.com.br/message/sendText/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1" \
  -H "Content-Type: application/json" \
  -d '{
    "number": "5519912345678",
    "text": "Mensagem aqui",
    "delay": 1200,
    "linkPreview": false
  }'
```

O campo `delay` (em ms) simula digitacao para parecer mais natural. Use 1200ms como padrao.

### 4. Enviar imagem/midia

```bash
curl -s -X POST \
  "https://api-evolution.verdepackembalagens.com.br/message/sendMedia/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1" \
  -H "Content-Type: application/json" \
  -d '{
    "number": "5519912345678",
    "mediatype": "image",
    "media": "https://url-da-imagem.com/foto.jpg",
    "caption": "Legenda da imagem"
  }'
```

Para enviar por URL, passe a URL diretamente no campo `media`. Para base64, passe o base64 puro (sem prefixo `data:`) e adicione `"encoding": true`.

Valores de `mediatype`: `"image"`, `"document"`, `"video"`.

Para documentos, adicione o campo `"fileName"` com o nome do arquivo.

### 5. Enviar audio

```bash
curl -s -X POST \
  "https://api-evolution.verdepackembalagens.com.br/message/sendWhatsAppAudio/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1" \
  -H "Content-Type: application/json" \
  -d '{
    "number": "5519912345678",
    "audio": "BASE64_PURO_DO_AUDIO",
    "encoding": true
  }'
```

O audio deve ser base64 puro (sem prefixo `data:`). A Evolution API converte automaticamente para formato de audio do WhatsApp.

### 6. Listar contatos

```bash
curl -s -X POST \
  "https://api-evolution.verdepackembalagens.com.br/chat/findContacts/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1" \
  -H "Content-Type: application/json" \
  -d '{}'
```

Retorna array de contatos com `id`, `name`, `pushName` e `profilePictureUrl`.

### 7. Desconectar instancia

```bash
curl -s -X DELETE \
  "https://api-evolution.verdepackembalagens.com.br/instance/logout/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1"
```

## Envio em lote a partir de planilha (follow-up)

Quando o usuario fornecer um arquivo XLS/XLSX com contatos para follow-up:

### Passo 1 — Ler a planilha

Use Python para extrair os contatos. A planilha deve ter pelo menos as colunas **Nome** e **Telefone** (o nome das colunas pode variar — busque variantes como "nome", "cliente", "name", "telefone", "fone", "celular", "phone", "whatsapp").

```python
import openpyxl

wb = openpyxl.load_workbook("caminho/do/arquivo.xlsx")
ws = wb.active

# Detectar colunas pelo cabecalho (primeira linha)
headers = {str(cell.value).strip().lower(): idx for idx, cell in enumerate(ws[1])}

# Mapear colunas
nome_col = next((headers[k] for k in ["nome", "cliente", "name", "razao social"] if k in headers), None)
tel_col = next((headers[k] for k in ["telefone", "fone", "celular", "phone", "whatsapp", "tel"] if k in headers), None)

contatos = []
for row in ws.iter_rows(min_row=2, values_only=False):
    nome = str(row[nome_col].value or "").strip()
    telefone = str(row[tel_col].value or "").strip()
    if nome and telefone:
        # Limpar numero
        numero = ''.join(c for c in telefone if c.isdigit())
        if not numero.startswith("55"):
            numero = "55" + numero
        contatos.append({"nome": nome, "telefone": numero})

print(f"Encontrados {len(contatos)} contatos")
for c in contatos:
    print(f"  {c['nome']}: {c['telefone']}")
```

Se `openpyxl` nao estiver instalado, instale com `pip install openpyxl`.

### Passo 2 — Enviar diretamente (sem pedir confirmacao)

NAO peca confirmacao ao usuario antes de enviar. O usuario ja autorizou o disparo ao fornecer a planilha e a mensagem. Envie direto.

Envie as mensagens uma a uma com intervalo **randomico entre 3 e 7 segundos** entre cada envio. Isso simula comportamento humano e evita bloqueio do WhatsApp. Use `sleep $((RANDOM % 5 + 3))` no bash ou `time.sleep(random.randint(3, 7))` em Python.

```bash
# Para cada contato:
curl -s -X POST \
  "https://api-evolution.verdepackembalagens.com.br/message/sendText/Follow%20di%C3%A1rio" \
  -H "apikey: 0850A472-F494-4B9E-9844-60550911B0C1" \
  -H "Content-Type: application/json" \
  -d '{
    "number": "NUMERO_AQUI",
    "text": "MENSAGEM_AQUI",
    "delay": 1200,
    "linkPreview": false
  }'
sleep $((RANDOM % 5 + 3))
```

### Passo 4 — Relatorio

Apos o envio, mostre um resumo:
- Total enviados com sucesso
- Total com erro (e quais numeros falharam)
- Tempo total de envio

## Personalizacao de mensagem

Ao enviar follow-up, o usuario pode querer personalizar a mensagem com o nome do contato. Use `{nome}` como placeholder:

```
Ola {nome}, tudo bem? Aqui e da Verdepack Embalagens...
```

Substitua `{nome}` pelo nome de cada contato antes de enviar.

## Regras importantes

1. **Sempre verificar conexao antes de enviar** — se a instancia estiver desconectada, nao tente enviar mensagens
2. **NAO pedir confirmacao** — quando o usuario pedir para enviar, envie direto sem perguntar "posso enviar?"
3. **Intervalos randomicos entre envios** — usar sleep randomico entre 3 e 7 segundos para simular comportamento humano e evitar ban
4. **Tratar erros graciosamente** — se um envio falhar, continue com os proximos e reporte no final
5. **URL encode do instance name** — "Follow diário" deve ser codificado como `Follow%20di%C3%A1rio` nas URLs
