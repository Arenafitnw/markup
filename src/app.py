from flask import Flask, render_template, request, jsonify, send_file
import xml.etree.ElementTree as ET
import json
import math
import os
import io
import csv
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16MB max file size

class MarkupCalculator:
    def __init__(self):
        self.FORMULAS_PADRAO = {
            "UMBRO": {
                "formula_text": "(custo * 1.04) * 2.2",
                "formula": lambda custo: (custo * 1.04) * 2.2,
                "descricao": "(Custo + 4%) x 2.2 → Arredondar para X.90"
            },
            "ADIDAS": {
                "formula_text": "custo * 2.5",
                "formula": lambda custo: custo * 2.5,
                "descricao": "Custo x 2.5 → Arredondar para X.90"
            },
            "NIKE": {
                "formula_text": "(custo * 1.06) * 2.3",
                "formula": lambda custo: (custo * 1.06) * 2.3,
                "descricao": "(Custo + 6%) x 2.3 → Arredondar para X.90"
            },
            "PADRAO": {
                "formula_text": "custo * 2.0",
                "formula": lambda custo: custo * 2.0,
                "descricao": "Custo x 2.0 → Arredondar para X.90"
            }
        }
        self.FORMULAS_MARKUP = self.FORMULAS_PADRAO.copy()
        self.carregar_formulas_salvas()
    
    def carregar_formulas_salvas(self):
        """Carrega as fórmulas salvas no arquivo JSON"""
        try:
            with open("formulas.json", "r") as f:
                formulas_salvas = json.load(f)
                
                for fornecedor, formula_data in formulas_salvas.items():
                    formula_func = lambda custo, f=formula_data["formula_text"]: eval(f.replace("custo", str(custo)))
                    
                    self.FORMULAS_MARKUP[fornecedor] = {
                        "formula_text": formula_data["formula_text"],
                        "formula": formula_func,
                        "descricao": formula_data["descricao"]
                    }
        except (FileNotFoundError, json.JSONDecodeError):
            pass
    
    def salvar_formulas(self):
        """Salva as fórmulas atuais em um arquivo JSON"""
        try:
            formulas_para_salvar = {}
            for fornecedor, data in self.FORMULAS_MARKUP.items():
                if fornecedor in self.FORMULAS_PADRAO:
                    padrao = self.FORMULAS_PADRAO[fornecedor]
                    if (data["formula_text"] == padrao["formula_text"] and 
                        data["descricao"] == padrao["descricao"]):
                        continue
                
                formulas_para_salvar[fornecedor] = {
                    "formula_text": data["formula_text"],
                    "descricao": data["descricao"]
                }
            
            with open("formulas.json", "w") as f:
                json.dump(formulas_para_salvar, f, indent=4)
                
        except Exception as e:
            print(f"Erro ao salvar fórmulas: {str(e)}")
    
    def arredondar_para_90(self, valor):
        """Arredonda o valor para terminar em .90 com diferença máxima de 5 reais"""
        if valor < 5.00:
            valor_inteiro = math.floor(valor)
            decimal = valor - valor_inteiro
            
            if decimal <= 0.40:
                return valor_inteiro + 0.90
            elif 0.40 < decimal <= 0.90:
                return valor_inteiro + 0.90
            else:
                return valor_inteiro + 1.90
        
        base = valor - 0.90
        return math.floor(base) + 0.90
    
    def processar_xml(self, xml_content):
        """Processa o conteúdo XML e retorna os produtos"""
        try:
            root = ET.fromstring(xml_content)
            products = []
            
            ns = {"ns": "http://www.portalfiscal.inf.br/nfe"}
            emitente = root.find(".//ns:emit/ns:xNome", ns)
            supplier = emitente.text.upper() if emitente is not None else ""
            
            for item in root.findall(".//ns:det", ns):
                prod_code = item.find("ns:prod/ns:cProd", ns).text.strip()
                ean_code = item.find("ns:prod/ns:cEAN", ns)
                ean_code = ean_code.text.strip() if ean_code is not None and ean_code.text else "SEM_EAN"
                prod_name = item.find("ns:prod/ns:xProd", ns).text.strip()
                
                valor_unit = item.find("ns:prod/ns:vUnCom", ns)
                custo = float(valor_unit.text) if valor_unit is not None else 0.0
                
                products.append({
                    "codigo": prod_code,
                    "name": prod_name,
                    "ean": ean_code,
                    "custo": custo,
                    "preco_calculado": 0.0,
                    "preco_sugerido": 0.0,
                    "markup": 0.0,
                    "supplier": supplier
                })
            
            return products, supplier
            
        except Exception as e:
            raise Exception(f"Erro ao processar XML: {str(e)}")
    
    def calcular_markup(self, products, formula_nome):
        """Calcula o markup para os produtos"""
        formula_data = self.FORMULAS_MARKUP.get(formula_nome, self.FORMULAS_MARKUP["PADRAO"])
        formula_func = formula_data["formula"]
        
        for product in products:
            custo = product["custo"]
            preco_bruto = formula_func(custo)
            preco_sugerido = self.arredondar_para_90(preco_bruto)
            markup = ((preco_sugerido - custo) / custo) * 100
            
            product["preco_calculado"] = preco_bruto
            product["preco_sugerido"] = preco_sugerido
            product["markup"] = markup
        
        return products

# Instância global do calculador
calculator = MarkupCalculator()

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/api/formulas")
def get_formulas():
    """Retorna as fórmulas disponíveis"""
    formulas = {}
    for nome, data in calculator.FORMULAS_MARKUP.items():
        formulas[nome] = {
            "descricao": data["descricao"],
            "formula_text": data["formula_text"]
        }
    return jsonify(formulas)

@app.route("/api/upload-xml", methods=["POST"])
def upload_xml():
    """Processa o upload do arquivo XML"""
    try:
        if "file" not in request.files:
            return jsonify({"error": "Nenhum arquivo enviado"}), 400
        
        file = request.files["file"]
        if file.filename == "":
            return jsonify({"error": "Nenhum arquivo selecionado"}), 400
        
        if not file.filename.lower().endswith(".xml"):
            return jsonify({"error": "Arquivo deve ser XML"}), 400
        
        xml_content = file.read().decode("utf-8")
        products, supplier = calculator.processar_xml(xml_content)
        
        return jsonify({
            "success": True,
            "products": products,
            "supplier": supplier
        })
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/calculate-markup", methods=["POST"])
def calculate_markup():
    """Calcula o markup para os produtos"""
    try:
        data = request.get_json()
        products = data.get("products", [])
        formula_nome = data.get("formula", "PADRAO")
        
        if not products:
            return jsonify({"error": "Nenhum produto para calcular"}), 400
        
        products_calculados = calculator.calcular_markup(products, formula_nome)
        
        return jsonify({
            "success": True,
            "products": products_calculados
        })
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/export-csv", methods=["POST"])
def export_csv():
    """Exporta os produtos para CSV"""
    try:
        data = request.get_json()
        products = data.get("products", [])
        
        if not products:
            return jsonify({"error": "Nenhum produto para exportar"}), 400
        
        # Criar arquivo CSV em memória
        output = io.StringIO()
        writer = csv.writer(output)
        
        # Cabeçalho
        writer.writerow(["Código", "EAN", "Produto", "Custo", "Preço Calculado", "Preço Sugerido", "Markup"])
        
        # Dados
        for product in products:
            writer.writerow([
                product["codigo"],
                product["ean"],
                product["name"],
                f"R$ {product["custo"]:.2f}",
                f"R$ {product["preco_calculado"]:.2f}" if product["preco_calculado"] > 0 else "-",
                f"R$ {product["preco_sugerido"]:.2f}" if product["preco_sugerido"] > 0 else "-",
                f"{product["markup"]:.1f}%" if product["markup"] > 0 else "-"
            ])
        
        output.seek(0)
        
        return send_file(
            io.BytesIO(output.getvalue().encode("utf-8")),
            mimetype="text/csv",
            as_attachment=True,
            download_name="produtos_markup.csv"
        )
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/save-formula", methods=["POST"])
def save_formula():
    """Salva uma nova fórmula"""
    try:
        data = request.get_json()
        fornecedor = data.get("fornecedor", "").strip().upper()
        descricao = data.get("descricao", "").strip()
        formula_text = data.get("formula_text", "").strip()
        
        if not fornecedor or not formula_text or not descricao:
            return jsonify({"error": "Preencha todos os campos"}), 400
        
        # Testar a fórmula
        try:
            custo_teste = 100
            resultado = eval(formula_text.replace("custo", str(custo_teste)))
            if not isinstance(resultado, (int, float)):
                raise ValueError("A fórmula deve retornar um número")
        except Exception as e:
            return jsonify({"error": f"Fórmula inválida: {str(e)}"}), 400
        
        # Adicionar a nova fórmula
        calculator.FORMULAS_MARKUP[fornecedor] = {
            "formula_text": formula_text,
            "formula": lambda custo, f=formula_text: eval(f.replace("custo", str(custo))),
            "descricao": descricao
        }
        
        # Salvar as fórmulas
        calculator.salvar_formulas()
        
        return jsonify({"success": True, "message": "Fórmula salva com sucesso!"})
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/update-product", methods=["POST"])
def update_product():
    """Atualiza um produto específico"""
    try:
        data = request.get_json()
        codigo = data.get("codigo")
        novo_custo = float(data.get("custo", 0))
        novo_preco = float(data.get("preco_sugerido", 0))
        
        if novo_custo <= 0 or novo_preco <= 0:
            return jsonify({"error": "Valores devem ser positivos"}), 400
        
        # Calcular novo markup
        markup = ((novo_preco - novo_custo) / novo_custo) * 100
        
        return jsonify({
            "success": True,
            "product": {
                "codigo": codigo,
                "custo": novo_custo,
                "preco_sugerido": novo_preco,
                "markup": markup,
                "preco_calculado": novo_preco
            }
        })
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500

if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=5000)



@app.route("/api/edit-formula", methods=["POST"])
def edit_formula():
    try:
        data = request.get_json()
        fornecedor = data.get("fornecedor", "").strip().upper()
        descricao = data.get("descricao", "").strip()
        formula_text = data.get("formula_text", "").strip()

        if not fornecedor or not formula_text or not descricao:
            return jsonify({"error": "Preencha todos os campos"}), 400

        if fornecedor not in calculator.FORMULAS_MARKUP:
            return jsonify({"error": "Fórmula não encontrada"}), 404

        # Testar a fórmula
        try:
            custo_teste = 100
            resultado = eval(formula_text.replace("custo", str(custo_teste)))
            if not isinstance(resultado, (int, float)):
                raise ValueError("A fórmula deve retornar um número")
        except Exception as e:
            return jsonify({"error": f"Fórmula inválida: {str(e)}"}), 400

        # Atualizar a fórmula existente
        calculator.FORMULAS_MARKUP[fornecedor] = {
            "formula_text": formula_text,
            "formula": lambda custo, f=formula_text: eval(f.replace("custo", str(custo))),
            "descricao": descricao
        }

        # Salvar as fórmulas
        calculator.salvar_formulas()

        return jsonify({"success": True, "message": "Fórmula atualizada com sucesso!"})

    except Exception as e:
        return jsonify({"error": str(e)}), 500




@app.route("/api/delete-formula", methods=["POST"])
def delete_formula():
    try:
        data = request.get_json()
        fornecedor = data.get("fornecedor", "").strip().upper()

        if not fornecedor:
            return jsonify({"error": "Fornecedor não especificado"}), 400

        if fornecedor not in calculator.FORMULAS_MARKUP:
            return jsonify({"error": "Fórmula não encontrada"}), 404

        # Não permitir a exclusão de fórmulas padrão
        if fornecedor in calculator.FORMULAS_PADRAO:
            return jsonify({"error": "Não é possível excluir fórmulas padrão"}), 400

        del calculator.FORMULAS_MARKUP[fornecedor]
        calculator.salvar_formulas()

        return jsonify({"success": True, "message": "Fórmula excluída com sucesso!"})

    except Exception as e:
        return jsonify({"error": str(e)}), 500



@app.route("/api/export-excel", methods=["POST"])
def export_excel():
    """Exporta os produtos para Excel com formatação"""
    try:
        data = request.get_json()
        products = data.get("products", [])
        
        if not products:
            return jsonify({"error": "Nenhum produto para exportar"}), 400
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Produtos Markup"
        
        # Definir estilos
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="667EEA", end_color="764BA2", fill_type="solid")
        header_border = Border(left=Side(style="thin"), 
                               right=Side(style="thin"), 
                               top=Side(style="thin"), 
                               bottom=Side(style="thin"))
        header_alignment = Alignment(horizontal="center", vertical="center")

        data_font = Font(color="000000")
        data_border = Border(left=Side(style="thin", color="E9ECEF"), 
                             right=Side(style="thin", color="E9ECEF"), 
                             top=Side(style="thin", color="E9ECEF"), 
                             bottom=Side(style="thin", color="E9ECEF"))
        data_alignment = Alignment(horizontal="left", vertical="center")

        # Cabeçalho
        headers = ["Código", "EAN", "Produto", "Custo", "Preço Calculado", "Preço Sugerido", "Markup"]
        ws.append(headers)
        
        for col_num, cell in enumerate(ws[1]):
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = header_alignment
            ws.column_dimensions[get_column_letter(col_num + 1)].width = 15 # Largura padrão

        # Ajustar largura de colunas específicas
        ws.column_dimensions[get_column_letter(headers.index("Produto") + 1)].width = 40
        ws.column_dimensions[get_column_letter(headers.index("Preço Calculado") + 1)].width = 20
        ws.column_dimensions[get_column_letter(headers.index("Preço Sugerido") + 1)].width = 20

        # Dados
        for product in products:
            row_data = [
                product["codigo"],
                product["ean"],
                product["name"],
                product["custo"],
                product["preco_calculado"] if product["preco_calculado"] > 0 else 0.0,
                product["preco_sugerido"] if product["preco_sugerido"] > 0 else 0.0,
                product["markup"] if product["markup"] > 0 else 0.0
            ]
            ws.append(row_data)
            
            for col_num, cell in enumerate(ws[ws.max_row]):
                cell.font = data_font
                cell.border = data_border
                cell.alignment = data_alignment
                
                # Formatação de moeda e porcentagem
                if headers[col_num] in ["Custo", "Preço Calculado", "Preço Sugerido"]:
                    cell.number_format = u'"R$"#,##0.00'
                elif headers[col_num] == "Markup":
                    cell.number_format = "0.00%"

        # Salvar o workbook em memória
        excel_bytes = io.BytesIO()
        wb.save(excel_bytes)
        excel_bytes.seek(0)
        
        return send_file(
            excel_bytes,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="produtos_markup.xlsx"
        )
        
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)



@app.route("/api/edit-formula", methods=["POST"])
def edit_formula():
    try:
        data = request.get_json()
        fornecedor = data.get("fornecedor", "").strip().upper()
        descricao = data.get("descricao", "").strip()
        formula_text = data.get("formula_text", "").strip()

        if not fornecedor or not formula_text or not descricao:
            return jsonify({"error": "Preencha todos os campos"}), 400

        if fornecedor not in calculator.FORMULAS_MARKUP:
            return jsonify({"error": "Fórmula não encontrada"}), 404

        # Testar a fórmula
        try:
            custo_teste = 100
            resultado = eval(formula_text.replace("custo", str(custo_teste)))
            if not isinstance(resultado, (int, float)):
                raise ValueError("A fórmula deve retornar um número")
        except Exception as e:
            return jsonify({"error": f"Fórmula inválida: {str(e)}"}), 400

        # Atualizar a fórmula existente
        calculator.FORMULAS_MARKUP[fornecedor] = {
            "formula_text": formula_text,
            "formula": lambda custo, f=formula_text: eval(f.replace("custo", str(custo))),
            "descricao": descricao
        }

        # Salvar as fórmulas
        calculator.salvar_formulas()

        return jsonify({"success": True, "message": "Fórmula atualizada com sucesso!"})

    except Exception as e:
        return jsonify({"error": str(e)}), 500




@app.route("/api/delete-formula", methods=["POST"])
def delete_formula():
    try:
        data = request.get_json()
        fornecedor = data.get("fornecedor", "").strip().upper()

        if not fornecedor:
            return jsonify({"error": "Fornecedor não especificado"}), 400

        if fornecedor not in calculator.FORMULAS_MARKUP:
            return jsonify({"error": "Fórmula não encontrada"}), 404

        # Não permitir a exclusão de fórmulas padrão
        if fornecedor in calculator.FORMULAS_PADRAO:
            return jsonify({"error": "Não é possível excluir fórmulas padrão"}), 400

        del calculator.FORMULAS_MARKUP[fornecedor]
        calculator.salvar_formulas()

        return jsonify({"success": True, "message": "Fórmula excluída com sucesso!"})

    except Exception as e:
        return jsonify({"error": str(e)}), 500




if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)



