"""
Automação de download de evidências por e-mail (Outlook Desktop - Windows)
"""
import os
import re
import json
import threading
import webbrowser
import time
from datetime import datetime
from flask import Flask, request, jsonify, Response

try:
    import win32com.client
    import pythoncom
except ImportError:
    win32com = None
    pythoncom = None

app = Flask(__name__)

BASEDIR = os.path.dirname(os.path.abspath(__file__)) if '__file__' in locals() else os.getcwd()
RAIZ_DOWNLOAD_DIR = os.path.join(os.path.expanduser("~"), "Downloads", "Evidencias")
REGISTRO_PATH = os.path.join(BASEDIR, "arquivos_baixados.json")

os.makedirs(RAIZ_DOWNLOAD_DIR, exist_ok=True)

# ---------------------------------------------------------------------
# Funções auxiliares
# ---------------------------------------------------------------------
def carregar_registro():
    if os.path.exists(REGISTRO_PATH):
        with open(REGISTRO_PATH, "r", encoding="utf-8") as f:
            try:
                return json.load(f)
            except json.JSONDecodeError:
                return {}
    return {}

def salvar_registro(registro):
    with open(REGISTRO_PATH, "w", encoding="utf-8") as f:
        json.dump(registro, f, ensure_ascii=False, indent=2)

def nome_seguro(texto):
    texto = re.sub(r'[\/*?:"<>|]', "", texto).strip()
    return texto if texto else "busca"

def extrair_fornecedor(remetente):
    return nome_seguro(remetente or "desconhecido")

def assunto_bate(assunto, termo):
    """
    Busca flexível: divide o termo pelos separadores | ; , e verifica
    se o assunto contém QUALQUER uma das partes (OR).
    Cada parte é comparada sem acentos/maiúsculas para máxima tolerância.
    """
    import unicodedata

    def normalizar(txt):
        txt = txt.lower()
        txt = unicodedata.normalize("NFD", txt)
        txt = "".join(c for c in txt if unicodedata.category(c) != "Mn")
        return txt

    assunto_norm = normalizar(assunto)
    # Divide por | ; ou ,
    partes = re.split(r"[|;,]", termo)
    partes = [p.strip() for p in partes if p.strip()]

    for parte in partes:
        # Dentro de cada parte, verifica se TODAS as palavras estão no assunto (AND)
        palavras = parte.split()
        if all(normalizar(p) in assunto_norm for p in palavras):
            return True

    return False

def eh_anexo_inline(anexo):
    """Retorna True se for imagem embutida de assinatura (não é anexo real)."""
    try:
        pa = anexo.PropertyAccessor
        content_id = pa.GetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x3712001E"
        )
        if content_id:
            return True
    except Exception:
        pass
    try:
        pa = anexo.PropertyAccessor
        flags = pa.GetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x37140003"
        )
        if int(flags) & 4:
            return True
    except Exception:
        pass
    return False

def abrir_navegador():
    time.sleep(1.5)
    webbrowser.open("http://localhost:5000")

# ---------------------------------------------------------------------
# Interface web (HTML embutido)
# ---------------------------------------------------------------------
PAGINA_HTML = """
<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <title>Buscador de Evidências</title>
    <style>
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f6f9; margin: 0; padding: 40px; color: #333; }
        .container { max-width: 620px; background: white; padding: 30px; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); margin: 0 auto; }
        h2 { color: #0078d4; margin-top: 0; display: flex; align-items: center; gap: 10px; }
        p { color: #666; line-height: 1.5; }
        .form-group { margin: 20px 0; }
        label { display: block; font-weight: bold; margin-bottom: 8px; }
        input[type="text"], input[type="date"] { width: 100%; padding: 12px; border: 1px solid #ccc; border-radius: 4px; box-sizing: border-box; font-size: 16px; }
        .dica { font-size: 12px; color: #888; margin-top: 5px; }
        button { background-color: #0078d4; color: white; border: none; padding: 12px 20px; font-size: 16px; border-radius: 4px; cursor: pointer; width: 100%; font-weight: bold; margin-top: 10px; }
        button:hover { background-color: #005a9e; }
        button:disabled { background-color: #9bb8d6; cursor: not-allowed; }
        .status { margin-top: 20px; padding: 15px; border-radius: 4px; display: none; white-space: pre-wrap; font-size: 14px; line-height: 1.7; }
        .info-box { background-color: #f0f4f8; border-left: 4px solid #0078d4; padding: 12px; font-size: 13px; margin-top: 20px; }
    </style>
</head>
<body>
    <div class="container">
        <h2>📎 Buscador de Evidências (Outlook Desktop)</h2>
        <p>Busca e-mails por assunto e período, organizando os anexos em pastas automáticas.</p>

        <div class="form-group">
            <label for="titulo">Termo ou assunto a pesquisar:</label>
            <input type="text" id="titulo" placeholder="Ex: Carta Oferta | Contrato | Evidência">
            <div class="dica">💡 Use <strong>|</strong> para buscar por mais de um termo ao mesmo tempo. Ex: <em>Carta Oferta | Analista</em></div>
        </div>

        <div class="form-group">
            <label for="dataInicio">Buscar e-mails recebidos a partir de:</label>
            <input type="date" id="dataInicio">
        </div>

        <button id="btnBuscar" onclick="executarBusca()">🔍 Pesquisar e Baixar Anexos</button>

        <div id="resultado" class="status"></div>

        <div class="info-box">
            <strong>Organização automática:</strong> Os arquivos são salvos em <code>Downloads/Evidencias/[termo]___[data]</code>.<br>
            Imagens de assinatura são ignoradas automaticamente. Arquivos já baixados não são repetidos.
        </div>
    </div>

    <script>
        const hoje = new Date().toISOString().split('T')[0];
        document.getElementById('dataInicio').value = hoje;

        async function executarBusca() {
            const btn = document.getElementById('btnBuscar');
            const resDiv = document.getElementById('resultado');
            const termo = document.getElementById('titulo').value.trim();
            const dataInicio = document.getElementById('dataInicio').value;

            if (!termo) { alert('Por favor, digite um termo para a busca.'); return; }
            if (!dataInicio) { alert('Por favor, selecione uma data de início.'); return; }

            const fmt = d => d.split('-').reverse().join('/');

            btn.disabled = true;
            btn.innerText = 'Processando...';
            resDiv.style.display = 'block';
            resDiv.style.backgroundColor = '#e1f5fe';
            resDiv.style.color = '#0277bd';
            resDiv.innerText = `⏳ Buscando e-mails de ${fmt(dataInicio)} até ${fmt(hoje)}...\nVarrendo caixa de entrada, aguarde.`;

            try {
                const resposta = await fetch('/buscar', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ titulo: termo, data_inicio: dataInicio })
                });

                const dados = await resposta.json();
                if (!resposta.ok) throw new Error(dados.erro || 'Erro desconhecido.');

                resDiv.style.backgroundColor = '#e8f5e9';
                resDiv.style.color = '#2e7d32';

                let txt = `✨ Busca concluída! Período: ${fmt(dataInicio)} até ${fmt(hoje)}\n\n`;
                txt += `• E-mails encontrados com o termo: ${dados.emails_encontrados}\n`;
                txt += `• Novos arquivos baixados: ${dados.arquivos_baixados.length}\n`;
                if (dados.arquivos_baixados.length > 0) {
                    dados.arquivos_baixados.forEach(a => txt += `  └─ ${a}\n`);
                }
                txt += `• Arquivos já baixados anteriormente (ignorados): ${dados.arquivos_ja_existentes.length}\n`;
                txt += `\n📂 Pasta de destino:\n${dados.pasta_destino}`;

                resDiv.innerText = txt;
            } catch (erro) {
                resDiv.style.backgroundColor = '#ffebee';
                resDiv.style.color = '#c62828';
                resDiv.innerText = `❌ Erro: ${erro.message}`;
            } finally {
                btn.disabled = false;
                btn.innerText = '🔍 Pesquisar e Baixar Anexos';
            }
        }
    </script>
</body>
</html>
"""

# ---------------------------------------------------------------------
# Rotas
# ---------------------------------------------------------------------
@app.route("/")
def home():
    return Response(PAGINA_HTML, mimetype="text/html")

@app.route("/buscar", methods=["POST"])
def buscar():
    if win32com is None:
        return jsonify({"erro": "Biblioteca 'pywin32' não instalada. Rode: pip install pywin32"}), 500

    dados = request.get_json() or {}
    titulo = (dados.get("titulo") or "").strip()
    data_inicio_str = dados.get("data_inicio")

    if not titulo:
        return jsonify({"erro": "Digite o título do e-mail."}), 400
    if not data_inicio_str:
        return jsonify({"erro": "Data de início não informada."}), 400

    pythoncom.CoInitialize()

    try:
        try:
            outlook_app = win32com.client.GetActiveObject("Outlook.Application")
        except Exception:
            outlook_app = win32com.client.Dispatch("Outlook.Application")
        outlook = outlook_app.GetNamespace("MAPI")
        inbox = outlook.GetDefaultFolder(6)
    except Exception as e:
        pythoncom.CoUninitialize()
        return jsonify({"erro": f"Erro ao conectar ao Outlook: {e}"}), 500

    try:
        registro = carregar_registro()
        baixados = []
        ja_existentes = []
        emails_encontrados = 0

        data_limite = datetime.strptime(data_inicio_str, "%Y-%m-%d")

        data_hoje_str = datetime.now().strftime("%Y-%m-%d")
        nome_subpasta = f"{nome_seguro(titulo)}___{data_hoje_str}"
        caminho_destino = os.path.join(RAIZ_DOWNLOAD_DIR, nome_subpasta)
        pasta_criada = False

        itens = inbox.Items
        itens.Sort("[ReceivedTime]", True)  # mais recentes primeiro

        for item in itens:
            try:
                if not hasattr(item, 'ReceivedTime') or item.ReceivedTime is None:
                    continue

                item_time = item.ReceivedTime.replace(tzinfo=None)

                # Usa continue (não break) para não perder e-mails fora de ordem
                if item_time < data_limite:
                    continue

                assunto = item.Subject or ""

                # Busca flexível: suporta | como separador de termos alternativos,
                # ignora acentos e maiúsculas
                if not assunto_bate(assunto, titulo):
                    continue

                emails_encontrados += 1

                try:
                    remetente = item.SenderName or "desconhecido"
                except Exception:
                    remetente = "desconhecido"

                fornecedor = extrair_fornecedor(remetente)
                data_email_str = item_time.strftime("%Y-%m-%d")

                try:
                    anexos = item.Attachments
                    qtd = anexos.Count
                except Exception:
                    continue

                if qtd == 0:
                    continue

                for i in range(1, qtd + 1):
                    try:
                        anexo = anexos.Item(i)
                        nome_arquivo = anexo.FileName
                        tamanho = anexo.Size
                    except Exception:
                        continue

                    if not nome_arquivo:
                        continue

                    # Ignora imagens de assinatura embutidas
                    if eh_anexo_inline(anexo):
                        continue

                    chave = f"{nome_arquivo}_{tamanho}"
                    if chave in registro:
                        ja_existentes.append(registro[chave])
                        continue

                    extensao = os.path.splitext(nome_arquivo)[1] or ""
                    novo_nome = f"{nome_seguro(fornecedor)}___{data_email_str}{extensao}"

                    if not pasta_criada:
                        os.makedirs(caminho_destino, exist_ok=True)
                        pasta_criada = True

                    caminho = os.path.join(caminho_destino, novo_nome)
                    contador = 1
                    nome_base = os.path.splitext(novo_nome)[0]
                    while os.path.exists(caminho):
                        novo_nome = f"{nome_base}_{contador}{extensao}"
                        caminho = os.path.join(caminho_destino, novo_nome)
                        contador += 1

                    try:
                        anexo.SaveAsFile(caminho)
                        registro[chave] = novo_nome
                        baixados.append(novo_nome)
                    except Exception as e:
                        print(f"Erro ao salvar {nome_arquivo}: {e}")

            except Exception:
                continue

        salvar_registro(registro)

        return jsonify({
            "emails_encontrados": emails_encontrados,
            "arquivos_baixados": baixados,
            "arquivos_ja_existentes": ja_existentes,
            "pasta_destino": caminho_destino if pasta_criada else RAIZ_DOWNLOAD_DIR
        })

    except Exception as e:
        return jsonify({"erro": f"Erro durante o processamento: {e}"}), 500
    finally:
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    print("Iniciando servidor... Abrindo navegador em http://localhost:5000")
    threading.Thread(target=abrir_navegador, daemon=True).start()
    app.run(debug=False, port=5000, use_reloader=False)