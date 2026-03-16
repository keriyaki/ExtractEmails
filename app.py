# -*- coding: utf-8 -*-
from flask import Flask, render_template_string, request, redirect, url_for, jsonify, send_file, session
import os
import re
import uuid
import time
from openpyxl import Workbook, load_workbook

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_FOLDER = os.path.join(BASE_DIR, "")

app = Flask(__name__, static_folder=STATIC_FOLDER, static_url_path='/static')
app.secret_key = 'sua-chave-secreta-aqui'

def cleanup_old_xlsx(current_file_path=None, days=3):
    now = time.time()
    cutoff = now - days * 24 * 60 * 60
    try:
        for name in os.listdir(STATIC_FOLDER):
            if not name.lower().endswith(".xlsx"):
                continue
            path = os.path.join(STATIC_FOLDER, name)
            if current_file_path and os.path.abspath(path) == os.path.abspath(current_file_path):
                continue
            try:
                atime = os.path.getatime(path)
                mtime = os.path.getmtime(path)
                if atime < cutoff and mtime < cutoff:
                    os.remove(path)
            except Exception:
                pass
    except Exception:
        pass

@app.before_request
def ensure_user_file():
    if "user_id" not in session:
        session["user_id"] = str(uuid.uuid4())
    session["user_file"] = os.path.join(STATIC_FOLDER, f"{session['user_id']}.xlsx")
    cleanup_old_xlsx(session["user_file"], days=3)
    if not os.path.exists(session["user_file"]):
        wb = Workbook()
        ws = wb.active
        ws.title = "Captação"
        ws.append(["Numeração", "Título do Congresso", "Emails"])
        wb.save(session["user_file"])

def get_next_number(user_file):
    wb = load_workbook(user_file)
    ws = wb.active
    if ws.max_row == 1:
        return 1
    else:
        last_num = 0
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row[0] is not None:
                try:
                    num = int(row[0])
                    if num > last_num:
                        last_num = num
                except ValueError:
                    pass
        return last_num + 1

@app.route('/', methods=['GET', 'POST'])
def index():
    error_message = ""
    user_file = session.get("user_file")
    if request.method == 'POST':
        numero_input = request.form.get('numero', '')
        titulo = request.form.get('titulo', '')
        emails = request.form.get('emails', '')
        email_pattern = re.compile(r'[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}')
        found = email_pattern.findall(emails)
        if not found:
            error_message = "Nenhum e-mail válido encontrado. Por favor, insira ao menos um e-mail válido."
        else:
            if numero_input.strip():
                try:
                    numero = int(numero_input)
                except ValueError:
                    numero = get_next_number(user_file)
            else:
                numero = get_next_number(user_file)
            wb = load_workbook(user_file)
            ws = wb.active
            ws.append([numero, titulo, emails])
            wb.save(user_file)
            return redirect(url_for('index'))
    wb = load_workbook(user_file)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    default_number = get_next_number(user_file)
    return render_template_string('''<!doctype html>
<html lang="pt-BR">
  <head>
    <meta charset="utf-8">
    <title>CADASTRO DE DADOS MANUAL</title>
    <style>
      body {
        margin: 0;
        padding: 0;
        min-height: 100vh;
        background: url("{{ url_for('static', filename='/static/bg.webp') }}") no-repeat center center fixed;
        background-size: cover;
        font-family: Arial, sans-serif;
        display: flex;
        flex-direction: column;
      }
      h1, h2 {
        margin-top: 20px;
        margin-bottom: 20px;
        color: #fff;
        text-shadow: 2px 2px 4px rgba(0,0,0,0.7);
        text-align: center;
      }
      .top-container {
        display: flex;
        flex-wrap: wrap;
        justify-content: space-around;
        width: 100%;
        max-width: 1920px;
        margin: 0 auto;
        margin-top: 20px;
      }
      .error-message {
        background-color: rgba(255, 0, 0, 0.8);
        color: #fff;
        padding: 10px;
        margin-bottom: 15px;
        border-radius: 5px;
        text-align: center;
        font-weight: bold;
      }
      .cadastro-form {
        background-color: rgba(0, 0, 0, 0.4);
        box-shadow: none;
        padding: 20px;
        border-radius: 8px;
        color: #fff;
        flex: 1 1 40%;
        margin: 10px;
      }
      .cadastro-form label {
        font-weight: bold;
        display: block;
        margin-bottom: 5px;
      }
      .cadastro-form input[type="text"] {
        font-size: 18px;
        margin-bottom: 15px;
        border: 2px solid #fff;
        border-radius: 4px;
        background-color: rgba(255,255,255,0.8);
        color: #000;
        padding: 5px 10px;
        width: 100%;
      }
      .cadastro-form input[type="submit"] {
        font-size: 20px;
        padding: 10px 20px;
        margin-top: 10px;
        cursor: pointer;
        color: #fff;
        background-color: #007BFF;
        border: none;
        border-radius: 4px;
      }
      .cadastro-form input[type="submit"]:hover {
        background-color: #0056b3;
      }
      .extrator-container {
        background-color: rgba(0, 0, 0, 0.4);
        box-shadow: none;
        color: #fff;
        padding: 20px;
        border-radius: 8px;
        flex: 1 1 40%;
        margin: 10px;
      }
      .extrator-container textarea {
        width: 100%;
        height: 120px;
        border: 2px solid #fff;
        border-radius: 4px;
        background-color: rgba(255,255,255,0.8);
        color: #000;
        padding: 5px 10px;
        font-size: 14px;
        resize: none;
      }
      .extrator-container .opcoes {
        margin-top: 10px;
      }
      .extrator-container label {
        font-weight: normal;
        margin-right: 10px;
      }
      .extrator-container select,
      .extrator-container input[type="text"],
      .extrator-container input[type="number"] {
        border: 2px solid #fff;
        border-radius: 4px;
        background-color: rgba(255,255,255,0.8);
        color: #000;
        padding: 3px 5px;
        font-size: 14px;
        margin-right: 10px;
      }
      .extrator-container input[type="checkbox"] {
        margin-right: 3px;
      }
      .extrator-container button {
        background-color: #007BFF;
        color: #fff;
        border: none;
        border-radius: 4px;
        padding: 8px 16px;
        font-size: 16px;
        cursor: pointer;
        margin-top: 10px;
      }
      .extrator-container button:hover {
        background-color: #0056b3;
      }
      #toggleTableBtn {
        background-color: #007BFF;
        color: #fff;
        border: none;
        border-radius: 4px;
        padding: 10px 16px;
        font-size: 16px;
        cursor: pointer;
        margin: 0 auto 10px;
        display: block;
      }
      #toggleTableBtn:hover {
        background-color: #0056b3;
      }
      #tableContainer {
        margin-top: 30px;
        margin-right: auto;
        margin-bottom: 20px;
        margin-left: auto;
        position: relative;
        width: 90%;
        max-width: 1920px;
      }
      table {
        border-collapse: collapse;
        width: 100%;
        font-size: 14px;
        background-color: rgba(255,255,255,0.8);
      }
      table, th, td {
        border: 1px solid #000;
      }
      th, td {
        padding: 5px;
        text-align: left;
        color: #000;
      }
      .table-buttons {
        position: absolute;
        top: -40px;
        right: 0;
        display: flex;
        align-items: center;
        gap: 10px;
        z-index: 10;
      }
      .table-buttons button, .table-buttons a button {
        font-size: 14px;
        padding: 6px 12px;
        white-space: nowrap;
        border: none;
        border-radius: 4px;
        cursor: pointer;
      }
      .btn-blue {
        background-color: #007BFF;
        color: #fff;
      }
      .btn-blue:hover {
        background-color: #0056b3;
      }
      .btn-red {
        background-color: #ff0000;
        color: #000;
      }
      .btn-red:hover {
        background-color: #cc0000;
      }
      #nomeRevista {
        font-size: 14px;
        padding: 6px 12px;
        border: 2px solid #000;
        border-radius: 4px;
        background-color: rgba(255,255,255,0.8);
        color: #000;
        width: 150px;
        margin-right: 1126px;
      }
      #nomeRevista:focus {
        border: 2px solid #000;
        outline: none;
      }
      .modal {
        display: none;
        position: fixed;
        top: 0; left: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,0.5);
        justify-content: center;
        align-items: center;
        z-index: 100;
      }
      .modal-content {
        background: #fff;
        padding: 20px;
        border-radius: 4px;
        text-align: center;
      }
      .modal-content button {
        margin: 10px;
        padding: 8px 16px;
        border: none;
        border-radius: 4px;
        cursor: pointer;
      }
    </style>
  </head>
  <body>
    <h1>CADASTRO DE DADOS MANUAL</h1>
    <div class="top-container">
      <form method="POST" class="cadastro-form">
        {% if error_message %}
          <div class="error-message">{{ error_message }}</div>
        {% endif %}
        <label for="numero">LINHA DA PLANILHA:</label>
        <input type="text" id="numero" name="numero" value="{{ default_number }}">
        <label for="titulo">TÍTULO:</label>
        <input type="text" id="titulo" name="titulo" required>
        <label for="emails">EMAILS:</label>
        <input type="text" id="emails" name="emails" required>
        <input type="submit" value="Cadastrar">
      </form>
      <div class="extrator-container">
        <textarea id="emailText" placeholder="Copie o conteúdo de qualquer documento, site ou texto e cole aqui. 
Feito isso basta clicar em 'Extrair e-mails'."></textarea>
        <div class="opcoes">
          <label>Separar os e-mails com:</label>
          <select id="emailSeparator">
            <option value=",">Vírgula</option>
            <option value=";">Ponto e vírgula (;)</option>
            <option value=" ">Espaço</option>
          </select>
          ou defina outro separador
          <input type="text" id="customSeparator" style="width:50px;" placeholder="Ex: ;">
          <br><br>
          <label>
            <input type="checkbox" id="groupEmails"> Fazer grupos de e-mails
          </label>
          <label>
            <input type="checkbox" id="alphabeticalOrder" checked> Deixar em ordem alfabética
          </label>
          <label>
            <input type="checkbox" id="lowercase" checked> Deixar letras minúsculas
          </label>
          <br><br>
          <label>Total de e-mails extraídos:</label>
          <input type="text" id="emailCount" readonly value="0" style="width:50px;">
          <label style="margin-left:20px;">Total de @:</label>
          <input type="text" id="atCount" readonly value="0" style="width:50px;">
          <br><br>
          <button type="button" id="extractBtn">Extrair e-mails</button>
        </div>
      </div>
    </div>
    <h2>CONGRESSOS CAPTADOS</h2>
    <button type="button" id="toggleTableBtn">OCULTAR</button>
    <div id="tableContainer">
      <div class="table-buttons">
        <input type="text" id="nomeRevista" placeholder="NOME DA REVISTA">
        <button type="button" id="clearTableBtn" class="btn-red">LIMPAR TABELA</button>
        <button type="button" id="downloadBtn" class="btn-blue">BAIXAR TABELA</button>
        <button type="button" id="editBtn" class="btn-blue">EDITAR TABELA</button>
      </div>
      <table id="congressTable">
        <tr>
          {% for header in rows[0] %}
            <th>{{ header }}</th>
          {% endfor %}
        </tr>
        {% for row in rows[1:]|reverse %}
        <tr>
          {% for cell in row %}
            <td>{{ cell }}</td>
          {% endfor %}
        </tr>
        {% endfor %}
      </table>
    </div>
    <div id="editModal" class="modal">
      <div class="modal-content">
        <p>DESEJA EDITAR A TABELA?</p>
        <button id="editConfirmBtn" class="btn-blue">SIM</button>
        <button id="editCancelBtn" class="btn-red">NÃO</button>
      </div>
    </div>
    <div id="saveModal" class="modal">
      <div class="modal-content">
        <p>DESEJA SALVAR A EDIÇÃO?</p>
        <button id="saveConfirmBtn" class="btn-blue">SIM</button>
        <button id="saveCancelBtn" class="btn-red">NÃO</button>
      </div>
    </div>
    <div id="clearModal1" class="modal">
      <div class="modal-content">
        <p>GOSTARIA DE LIMPAR A TABELA?</p>
        <button id="clearConfirmBtn1" class="btn-blue">SIM</button>
        <button id="clearCancelBtn1" class="btn-red">NÃO</button>
      </div>
    </div>
    <div id="clearModal2" class="modal">
      <div class="modal-content">
        <p>TEM CERTEZA?</p>
        <button id="clearConfirmBtn2" class="btn-blue">SIM</button>
        <button id="clearCancelBtn2" class="btn-red">NÃO</button>
      </div>
    </div>
    <script>
      var editingMode = false;
      var backupTableHTML = "";
      var tableElement = document.getElementById("congressTable");
      window.onload = function() {
        var numeroInput = document.getElementById('numero');
        var storedNumber = localStorage.getItem('numeroFixo');
        if (storedNumber) {
          numeroInput.value = storedNumber;
        }
        numeroInput.addEventListener('input', function() {
          localStorage.setItem('numeroFixo', this.value);
        });
      };
      document.addEventListener('DOMContentLoaded', function() {
        var toggleBtn = document.getElementById('toggleTableBtn');
        var tableContainer = document.getElementById('tableContainer');
        var isHidden = false;
        toggleBtn.addEventListener('click', function() {
          if (!isHidden) {
            tableContainer.style.display = 'none';
            toggleBtn.textContent = 'MOSTRAR TABELA';
            isHidden = true;
          } else {
            tableContainer.style.display = 'block';
            toggleBtn.textContent = 'OCULTAR';
            isHidden = false;
          }
        });
      });
      document.getElementById('editBtn').addEventListener('click', function(e) {
        e.stopPropagation();
        document.getElementById('editModal').style.display = 'flex';
      });
      document.getElementById('editConfirmBtn').addEventListener('click', function() {
        document.getElementById('editModal').style.display = 'none';
        backupTableHTML = tableElement.innerHTML;
        var tds = tableElement.getElementsByTagName('td');
        for (var i = 0; i < tds.length; i++) {
          tds[i].setAttribute('contenteditable', 'true');
        }
        editingMode = true;
      });
      document.getElementById('editCancelBtn').addEventListener('click', function() {
        document.getElementById('editModal').style.display = 'none';
      });
      document.addEventListener('click', function(e) {
        if (editingMode && !e.target.closest('#tableContainer') && !e.target.closest('.modal')) {
          if (document.getElementById('saveModal').style.display !== 'flex') {
            document.getElementById('saveModal').style.display = 'flex';
          }
        }
      });
      document.getElementById('saveConfirmBtn').addEventListener('click', function() {
        var newData = [];
        var rows = tableElement.rows;
        for (var i = 0; i < rows.length; i++) {
          var cells = rows[i].cells;
          var rowData = [];
          for (var j = 0; j < cells.length; j++) {
            rowData.push(cells[j].innerText.trim());
          }
          newData.push(rowData);
        }
        fetch("/update_table", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(newData)
        }).then(function(response) {
          return response.json();
        }).then(function(data) {
          if(data.status === "success"){
            disableEditing();
          }
          document.getElementById('saveModal').style.display = 'none';
        }).catch(function(error) {
          document.getElementById('saveModal').style.display = 'none';
        });
      });
      document.getElementById('saveCancelBtn').addEventListener('click', function() {
        tableElement.innerHTML = backupTableHTML;
        disableEditing();
        document.getElementById('saveModal').style.display = 'none';
      });
      function disableEditing() {
        var tds = tableElement.getElementsByTagName('td');
        for (var i = 0; i < tds.length; i++) {
          tds[i].removeAttribute('contenteditable');
        }
        editingMode = false;
      }
      document.getElementById('extractBtn').addEventListener('click', function() {
        var text = document.getElementById('emailText').value || '';
        var separatorSelect = document.getElementById('emailSeparator').value;
        var customSeparator = document.getElementById('customSeparator').value;
        var groupEmails = document.getElementById('groupEmails').checked;
        var alphabeticalOrder = document.getElementById('alphabeticalOrder').checked;
        var lowercase = document.getElementById('lowercase').checked;
        var totalAt = (text.match(/@/g) || []).length;
        document.getElementById('atCount').value = totalAt;
        var replacedText = text.replace(
          /{([^}]+)}\s*(@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})/g,
          function(_, namesGroup, domain) {
            var splitted = namesGroup.split(/[,;\s]+/);
            splitted = splitted.filter(function(x) { return x.trim() !== ''; });
            var expanded = splitted.map(function(name) {
              return name.trim() + domain;
            });
            return expanded.join(', ');
          }
        );
        var normalRegex = /[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/g;
        var extendedEmailRegex = /[a-zA-Z0-9._%+\-]+\s*@\s*[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/g;

        var foundNormal = replacedText.match(normalRegex) || [];
        var foundExtended = replacedText.match(extendedEmailRegex) || [];
        var found = foundNormal.concat(foundExtended);
        var emails = found.map(function(e) {
          return e.trim();
        });
        if (lowercase) {
          emails = emails.map(function(e) { return e.toLowerCase(); });
        }
        emails = emails.filter(function(item, index) {
          return emails.indexOf(item) === index;
        });
        if (alphabeticalOrder) {
          emails.sort();
        }
        var finalString;
        if (groupEmails) {
          var grouped = [];
          var size = 50;
          for (var i = 0; i < emails.length; i += size) {
            grouped.push(emails.slice(i, i + size).join(getSeparator(separatorSelect, customSeparator)));
          }
          finalString = grouped.join('\\n');
        } else {
          finalString = emails.join(getSeparator(separatorSelect, customSeparator));
        }
        document.getElementById('emails').value = finalString;
        document.getElementById('emailCount').value = emails.length;
      });
      function getSeparator(selected, custom) {
        if (custom && custom.trim() !== '') {
          return custom.trim();
        }
        return selected;
      }
      document.getElementById('clearTableBtn').addEventListener('click', function(e) {
        e.stopPropagation();
        document.getElementById('clearModal1').style.display = 'flex';
      });
      document.getElementById('clearConfirmBtn1').addEventListener('click', function() {
        document.getElementById('clearModal1').style.display = 'none';
        document.getElementById('clearModal2').style.display = 'flex';
      });
      document.getElementById('clearCancelBtn1').addEventListener('click', function() {
        document.getElementById('clearModal1').style.display = 'none';
      });
      document.getElementById('clearConfirmBtn2').addEventListener('click', function() {
        fetch("/clear_table", {
          method: "POST"
        }).then(function(response) {
          return response.json();
        }).then(function(data) {
          if(data.status === "success"){
            location.reload();
          }
          document.getElementById('clearModal2').style.display = 'none';
        }).catch(function(error) {
          document.getElementById('clearModal2').style.display = 'none';
        });
      });
      document.getElementById('clearCancelBtn2').addEventListener('click', function() {
        document.getElementById('clearModal2').style.display = 'none';
      });
      document.getElementById('downloadBtn').addEventListener('click', function(e) {
        var nomeRevista = document.getElementById('nomeRevista').value.trim();
        if (!nomeRevista) {
          alert("Por favor, preencha o nome da revista antes de baixar a tabela.");
          return;
        }
        window.location.href = "/download?nome=" + encodeURIComponent(nomeRevista);
      });
    </script>
  </body>
</html>''', error_message=error_message, rows=rows, default_number=default_number)

@app.route('/update_table', methods=['POST'])
def update_table():
    data = request.get_json()
    user_file = session.get("user_file")
    wb = load_workbook(user_file)
    ws = wb.active
    ws.delete_rows(1, ws.max_row)
    for row in data:
        ws.append(row)
    wb.save(user_file)
    return jsonify(status="success")

@app.route('/clear_table', methods=['POST'])
def clear_table():
    user_file = session.get("user_file")
    wb = load_workbook(user_file)
    ws = wb.active
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    wb.save(user_file)
    return jsonify(status="success")

@app.route('/download')
def download_file():
    user_file = session.get("user_file")
    nome = request.args.get("nome", "").strip()
    if not nome:
        return redirect(url_for('index'))
    if user_file and os.path.exists(user_file):
        return send_file(user_file, as_attachment=True, download_name=f"{nome}.xlsx")
    return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(host="0.0.0.0", port=5000, debug=True)
