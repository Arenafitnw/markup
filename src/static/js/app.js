// Arena Fit - Calculadora de Markup JavaScript

class MarkupApp {
    constructor() {
        this.products = [];
        this.formulas = {};
        this.currentSupplier = '';
        this.editingProductIndex = -1;
        
        this.init();
    }
    
    init() {
        this.loadFormulas();
        this.bindEvents();
        this.updateStatus('Pronto para carregar XML');
    }
    
    bindEvents() {
        // File upload
        document.getElementById('xmlFile').addEventListener('change', (e) => {
            this.handleFileUpload(e);
        });
        
        // Calculate markup
        document.getElementById('calculateBtn').addEventListener('click', () => {
            this.calculateMarkup();
        });
        
        // Export Excel
        document.getElementById('exportBtn').addEventListener('click', () => {
            this.exportExcel();
        });
        
        // Edit formulas
        document.getElementById('editFormulasBtn').addEventListener('click', () => {
            this.showEditFormulasModal();
        });
        
        // Formula selection change
        document.getElementById('formulaSelect').addEventListener('change', (e) => {
            this.updateFormulaDescription(e.target.value);
        });
        
        // Save product edit
        document.getElementById('saveProductBtn').addEventListener('click', () => {
            this.saveProductEdit();
        });
        
        // Save formula
        document.getElementById('saveFormulaBtn').addEventListener('click', () => {
            this.saveFormula();
        });
    }
    
    async loadFormulas() {
        try {
            const response = await fetch('/api/formulas');
            this.formulas = await response.json();
            this.updateFormulaSelect();
        } catch (error) {
            console.error('Erro ao carregar fórmulas:', error);
            this.showAlert('Erro ao carregar fórmulas', 'danger');
        }
    }
    
    updateFormulaSelect() {
        const select = document.getElementById('formulaSelect');
        select.innerHTML = '';
        
        Object.keys(this.formulas).forEach(nome => {
            const option = document.createElement('option');
            option.value = nome;
            option.textContent = nome;
            select.appendChild(option);
        });
        
        // Auto-select based on supplier
        if (this.currentSupplier) {
            for (const fornecedor of Object.keys(this.formulas)) {
                if (this.currentSupplier.includes(fornecedor)) {
                    select.value = fornecedor;
                    break;
                }
            }
        }
        
        this.updateFormulaDescription(select.value);
    }
    
    updateFormulaDescription(formulaName) {
        const description = document.getElementById('formulaDescription');
        if (this.formulas[formulaName]) {
            description.textContent = this.formulas[formulaName].descricao;
        } else {
            description.textContent = 'Selecione uma fórmula';
        }
    }
    
    async handleFileUpload(event) {
        const file = event.target.files[0];
        if (!file) return;
        
        if (!file.name.toLowerCase().endsWith('.xml')) {
            this.showAlert('Por favor, selecione um arquivo XML válido', 'danger');
            return;
        }
        
        this.showLoading(true);
        this.updateStatus('Processando XML...');
        
        const formData = new FormData();
        formData.append('file', file);
        
        try {
            const response = await fetch('/api/upload-xml', {
                method: 'POST',
                body: formData
            });
            
            const result = await response.json();
            
            if (result.success) {
                this.products = result.products;
                this.currentSupplier = result.supplier;
                this.updateProductsTable();
                this.updateFormulaSelect();
                this.enableButtons();
                this.updateStatus(`XML carregado: ${file.name} - ${result.supplier}`);
                this.showAlert(`XML de ${result.supplier} carregado com sucesso!`, 'success');
            } else {
                this.showAlert(result.error, 'danger');
                this.updateStatus('Erro ao carregar XML');
            }
        } catch (error) {
            console.error('Erro:', error);
            this.showAlert('Erro ao processar arquivo XML', 'danger');
            this.updateStatus('Erro ao carregar XML');
        } finally {
            this.showLoading(false);
        }
    }
    
    async calculateMarkup() {
        if (this.products.length === 0) {
            this.showAlert('Nenhum produto carregado para cálculo', 'warning');
            return;
        }
        
        const formula = document.getElementById('formulaSelect').value;
        this.showLoading(true);
        this.updateStatus('Calculando markup...');
        
        try {
            const response = await fetch('/api/calculate-markup', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    products: this.products,
                    formula: formula
                })
            });
            
            const result = await response.json();
            
            if (result.success) {
                this.products = result.products;
                this.updateProductsTable();
                this.updateStatus(`Markup calculado - ${formula}`);
                this.showAlert(`Markup calculado usando fórmula: ${formula}`, 'success');
            } else {
                this.showAlert(result.error, 'danger');
            }
        } catch (error) {
            console.error('Erro:', error);
            this.showAlert('Erro ao calcular markup', 'danger');
        } finally {
            this.showLoading(false);
        }
    }
    
    async exportExcel() {
        if (this.products.length === 0) {
            this.showAlert('Nenhum produto para exportar', 'warning');
            return;
        }
        
        this.showLoading(true);
        this.updateStatus('Exportando para Excel...');
        
        try {
            const response = await fetch('/api/export-excel', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    products: this.products
                })
            });
            
            if (response.ok) {
                const blob = await response.blob();
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = 'produtos_markup.xlsx';
                document.body.appendChild(a);
                a.click();
                window.URL.revokeObjectURL(url);
                document.body.removeChild(a);
                
                this.updateStatus('Excel exportado com sucesso');
                this.showAlert('Arquivo Excel exportado com sucesso!', 'success');
            } else {
                const result = await response.json();
                this.showAlert(result.error, 'danger');
            }
        } catch (error) {
            console.error('Erro:', error);
            this.showAlert('Erro ao exportar Excel', 'danger');
        } finally {
            this.showLoading(false);
        }
    }
    
    updateProductsTable() {
        const tbody = document.getElementById('productsTableBody');
        tbody.innerHTML = '';
        
        if (this.products.length === 0) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="8" class="text-center text-muted">
                        <i class="fas fa-upload fa-3x mb-3"></i>
                        <p>Carregue um arquivo XML para começar</p>
                    </td>
                </tr>
            `;
            return;
        }
        
        this.products.forEach((product, index) => {
            const row = document.createElement('tr');
            row.className = 'table-row-animated';
            
            const markup = product.markup;
            const markupClass = markup > 100 ? 'markup-high' : markup < 50 ? 'markup-low' : '';
            
            row.innerHTML = `
                <td>${product.codigo}</td>
                <td>${product.ean}</td>
                <td>${product.name}</td>
                <td class="price-positive">R$ ${product.custo.toFixed(2)}</td>
                <td>${product.preco_calculado > 0 ? `R$ ${product.preco_calculado.toFixed(2)}` : '-'}</td>
                <td class="price-positive">${product.preco_sugerido > 0 ? `R$ ${product.preco_sugerido.toFixed(2)}` : '-'}</td>
                <td><span class="${markupClass}">${product.markup > 0 ? `${product.markup.toFixed(1)}%` : '-'}</span></td>
                <td>
                    <button class="btn btn-sm btn-outline-primary" onclick="app.editProduct(${index})">
                        <i class="fas fa-edit"></i>
                    </button>
                </td>
            `;
            
            tbody.appendChild(row);
        });
    }
    
    editProduct(index) {
        this.editingProductIndex = index;
        const product = this.products[index];
        
        document.getElementById('editCodigo').value = product.codigo;
        document.getElementById('editNome').value = product.name;
        document.getElementById('editCusto').value = product.custo.toFixed(2);
        document.getElementById('editPreco').value = product.preco_sugerido.toFixed(2);
        
        const modal = new bootstrap.Modal(document.getElementById('editProductModal'));
        modal.show();
    }
    
    async saveProductEdit() {
        if (this.editingProductIndex === -1) return;
        
        const codigo = document.getElementById('editCodigo').value;
        const custo = parseFloat(document.getElementById('editCusto').value);
        const preco = parseFloat(document.getElementById('editPreco').value);
        
        if (custo <= 0 || preco <= 0) {
            this.showAlert('Valores devem ser positivos', 'danger');
            return;
        }
        
        try {
            const response = await fetch('/api/update-product', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    codigo: codigo,
                    custo: custo,
                    preco_sugerido: preco
                })
            });
            
            const result = await response.json();
            
            if (result.success) {
                // Update the product in the array
                const product = this.products[this.editingProductIndex];
                product.custo = custo;
                product.preco_sugerido = preco;
                product.preco_calculado = preco;
                product.markup = ((preco - custo) / custo) * 100;
                
                this.updateProductsTable();
                
                const modal = bootstrap.Modal.getInstance(document.getElementById('editProductModal'));
                modal.hide();
                
                this.showAlert('Produto atualizado com sucesso!', 'success');
            } else {
                this.showAlert(result.error, 'danger');
            }
        } catch (error) {
            console.error('Erro:', error);
            this.showAlert('Erro ao atualizar produto', 'danger');
        }
    }
    
    showEditFormulasModal() {
        this.updateFormulasTable();
        const modal = new bootstrap.Modal(document.getElementById('editFormulasModal'));
        modal.show();
    }
    
    updateFormulasTable() {
        const tbody = document.getElementById('formulasTableBody');
        tbody.innerHTML = '';
        
        Object.entries(this.formulas).forEach(([nome, data]) => {
            const row = document.createElement('tr');
            row.style.cursor = 'pointer';
            
            // Calculate example
            const exemplo = this.calculateExample(data.formula_text, 100);
            const arredondado = this.arredondarPara90(exemplo);
            
            // Check if it's a default formula
            const isDefault = ['UMBRO', 'ADIDAS', 'NIKE', 'PADRAO'].includes(nome);
            
            row.innerHTML = `
                <td><strong>${nome}</strong></td>
                <td>${data.descricao}</td>
                <td>R$ ${exemplo.toFixed(2)} → R$ ${arredondado.toFixed(2)}</td>
                <td>
                    <button class="btn btn-sm btn-outline-primary me-2" onclick="app.editFormula('${nome}')">
                        <i class="fas fa-edit"></i> Editar
                    </button>
                    ${!isDefault ? `<button class="btn btn-sm btn-outline-danger" onclick="app.deleteFormula('${nome}')">
                        <i class="fas fa-trash"></i> Excluir
                    </button>` : '<span class="text-muted">Padrão</span>'}
                </td>
            `;
            
            tbody.appendChild(row);
        });
    }
    
    calculateExample(formula, custo) {
        try {
            return eval(formula.replace(/custo/g, custo));
        } catch (error) {
            return 0;
        }
    }
    
    arredondarPara90(valor) {
        if (valor < 5.00) {
            const valorInteiro = Math.floor(valor);
            const decimal = valor - valorInteiro;
            
            if (decimal <= 0.40) {
                return valorInteiro + 0.90;
            } else if (decimal > 0.40 && decimal <= 0.90) {
                return valorInteiro + 0.90;
            } else {
                return valorInteiro + 1.90;
            }
        }
        
        const base = valor - 0.90;
        return Math.floor(base) + 0.90;
    }
    
    async saveFormula() {
        const fornecedor = document.getElementById('newFornecedor').value.trim().toUpperCase();
        const descricao = document.getElementById('newDescricao').value.trim();
        const formula = document.getElementById('newFormula').value.trim();
        const isEditing = document.getElementById('newFornecedor').dataset.editing === 'true';
        
        if (!fornecedor || !descricao || !formula) {
            this.showAlert('Preencha todos os campos', 'danger');
            return;
        }
        
        try {
            const endpoint = isEditing ? '/api/edit-formula' : '/api/save-formula';
            const response = await fetch(endpoint, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    fornecedor: fornecedor,
                    descricao: descricao,
                    formula_text: formula
                })
            });
            
            const result = await response.json();
            
            if (result.success) {
                // Clear form
                this.clearFormulaForm();
                
                // Reload formulas
                await this.loadFormulas();
                this.updateFormulasTable();
                
                this.showAlert(result.message, 'success');
            } else {
                this.showAlert(result.error, 'danger');
            }
        } catch (error) {
            console.error('Erro:', error);
            this.showAlert('Erro ao salvar fórmula', 'danger');
        }
    }
    
    editFormula(nome) {
        const formula = this.formulas[nome];
        if (!formula) return;
        
        document.getElementById('newFornecedor').value = nome;
        document.getElementById('newDescricao').value = formula.descricao;
        document.getElementById('newFormula').value = formula.formula_text;
        document.getElementById('newFornecedor').dataset.editing = 'true';
        document.getElementById('newFornecedor').disabled = true;
        
        // Update button text
        document.getElementById('saveFormulaBtn').textContent = 'Atualizar Fórmula';
        
        // Add cancel button if not exists
        if (!document.getElementById('cancelEditBtn')) {
            const cancelBtn = document.createElement('button');
            cancelBtn.id = 'cancelEditBtn';
            cancelBtn.type = 'button';
            cancelBtn.className = 'btn btn-secondary ms-2';
            cancelBtn.textContent = 'Cancelar';
            cancelBtn.onclick = () => this.cancelEdit();
            document.getElementById('saveFormulaBtn').parentNode.appendChild(cancelBtn);
        }
    }
    
    async deleteFormula(nome) {
        if (!confirm(`Tem certeza que deseja excluir a fórmula "${nome}"?`)) {
            return;
        }
        
        try {
            const response = await fetch('/api/delete-formula', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    fornecedor: nome
                })
            });
            
            const result = await response.json();
            
            if (result.success) {
                // Reload formulas
                await this.loadFormulas();
                this.updateFormulasTable();
                
                this.showAlert(result.message, 'success');
            } else {
                this.showAlert(result.error, 'danger');
            }
        } catch (error) {
            console.error('Erro:', error);
            this.showAlert('Erro ao excluir fórmula', 'danger');
        }
    }
    
    cancelEdit() {
        this.clearFormulaForm();
        
        // Remove cancel button
        const cancelBtn = document.getElementById('cancelEditBtn');
        if (cancelBtn) {
            cancelBtn.remove();
        }
    }
    
    clearFormulaForm() {
        document.getElementById('newFornecedor').value = '';
        document.getElementById('newDescricao').value = '';
        document.getElementById('newFormula').value = '';
        document.getElementById('newFornecedor').dataset.editing = 'false';
        document.getElementById('newFornecedor').disabled = false;
        document.getElementById('saveFormulaBtn').textContent = 'Salvar Fórmula';
    }
    
    enableButtons() {
        document.getElementById('calculateBtn').disabled = false;
        document.getElementById('exportBtn').disabled = false;
    }
    
    updateStatus(message) {
        document.getElementById('statusText').textContent = message;
    }
    
    showLoading(show) {
        const overlay = document.getElementById('loadingOverlay');
        overlay.style.display = show ? 'flex' : 'none';
    }
    
    showAlert(message, type) {
        // Create alert element
        const alertDiv = document.createElement('div');
        alertDiv.className = `alert alert-${type} alert-dismissible fade show position-fixed`;
        alertDiv.style.cssText = 'top: 20px; right: 20px; z-index: 9999; min-width: 300px;';
        alertDiv.innerHTML = `
            ${message}
            <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
        `;
        
        document.body.appendChild(alertDiv);
        
        // Auto remove after 5 seconds
        setTimeout(() => {
            if (alertDiv.parentNode) {
                alertDiv.remove();
            }
        }, 5000);
    }
}

// Initialize app when DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
    window.app = new MarkupApp();
});

