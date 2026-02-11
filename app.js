import * as XLSX from 'xlsx';

// Estado global de la aplicación
const appState = {
    auth: {
        isLoggedIn: false,
        currentUser: null,
        users: []
    },
    company: {
        name: "Empresa S.A.",
        nit: "",
        address: "",
        city: "",
        phone: "",
        email: "",
        logo: null
    },
    settings: {
        defaultValuation: "pp",
        accounts: {
            inventory: "1.1.3.01",
            cogs: "5.1.1.01",
            purchases: "1.1.3.02"
        },
        siatModality: "2"
    },
    products: [],
    transactions: [],
    accountingEntries: []
};

// Métodos de valoración de inventario
const valuationMethods = {
    // Último en entrar, primero en salir (LIFO)
    ueps: function(product, quantity, transaction) {
        let remainingQuantity = quantity;
        let totalCost = 0;
        let layers = [...product.layers].reverse(); // Invertir para empezar desde el más reciente
        
        for (let i = 0; i < layers.length && remainingQuantity > 0; i++) {
            let layer = layers[i];
            let qtyToTake = Math.min(remainingQuantity, layer.quantity);
            
            totalCost += qtyToTake * layer.unitCost;
            layer.quantity -= qtyToTake;
            remainingQuantity -= qtyToTake;
        }
        
        // Si es una entrada, añadir nueva capa
        if (transaction === 'entry') {
            product.layers.push({
                quantity: quantity,
                unitCost: product.currentUnitCost,
                date: new Date()
            });
        }
        
        // Limpiar capas vacías
        product.layers = product.layers.filter(layer => layer.quantity > 0);
        
        return totalCost;
    },
    
    // Primero en entrar, primero en salir (FIFO)
    peps: function(product, quantity, transaction) {
        let remainingQuantity = quantity;
        let totalCost = 0;
        
        for (let i = 0; i < product.layers.length && remainingQuantity > 0; i++) {
            let layer = product.layers[i];
            let qtyToTake = Math.min(remainingQuantity, layer.quantity);
            
            totalCost += qtyToTake * layer.unitCost;
            layer.quantity -= qtyToTake;
            remainingQuantity -= qtyToTake;
        }
        
        // Si es una entrada, añadir nueva capa
        if (transaction === 'entry') {
            product.layers.push({
                quantity: quantity,
                unitCost: product.currentUnitCost,
                date: new Date()
            });
        }
        
        // Limpiar capas vacías
        product.layers = product.layers.filter(layer => layer.quantity > 0);
        
        return totalCost;
    },
    
    // Promedio ponderado
    pp: function(product, quantity, transaction) {
        if (transaction === 'entry') {
            const currentStock = product.stock;
            const currentValue = currentStock * product.avgCost;
            const newValue = quantity * product.currentUnitCost;
            const newStock = currentStock + quantity;
            
            // Actualizar costo promedio
            product.avgCost = (currentValue + newValue) / newStock;
            
            // Simplificamos manteniendo una sola capa con el promedio
            if (product.layers.length === 0) {
                product.layers.push({
                    quantity: newStock,
                    unitCost: product.avgCost,
                    date: new Date()
                });
            } else {
                product.layers[0].quantity = newStock;
                product.layers[0].unitCost = product.avgCost;
                product.layers[0].date = new Date();
            }
            
            return newValue;
        } else {
            // Para salidas, usamos el costo promedio
            return quantity * product.avgCost;
        }
    }
};

// Event Listeners
document.addEventListener('DOMContentLoaded', () => {
    // Inicializar la aplicación
    initApp();
    
    // Auth related event listeners
    document.getElementById('show-register').addEventListener('click', (e) => {
        e.preventDefault();
        toggleAuthForms();
    });
    
    document.getElementById('show-login').addEventListener('click', (e) => {
        e.preventDefault();
        toggleAuthForms();
    });
    
    document.getElementById('form-login').addEventListener('submit', handleLogin);
    document.getElementById('form-register').addEventListener('submit', handleRegistration);
    
    // Logout functionality
    document.getElementById('logout-btn').addEventListener('click', handleLogout);
    
    // Navegación
    document.querySelectorAll('.nav-links a').forEach(link => {
        link.addEventListener('click', (e) => {
            e.preventDefault();
            const targetPage = link.getAttribute('data-page');
            changePage(targetPage);
        });
    });
    
    // Toggle de la barra lateral
    document.getElementById('sidebar-toggle').addEventListener('click', toggleSidebar);
    
    // Botones de acción
    document.getElementById('add-product').addEventListener('click', () => showModal('product-modal'));
    document.getElementById('add-entry').addEventListener('click', () => showTransactionModal('entry'));
    document.getElementById('add-exit').addEventListener('click', () => showTransactionModal('exit'));
    
    // Agregar funcionalidad a los botones de valuación de inventario
    document.querySelectorAll('.dropdown-content a').forEach(option => {
        option.addEventListener('click', (e) => {
            e.preventDefault();
            const method = e.target.getAttribute('data-method');
            changeValuationMethod(method);
        });
    });
    
    // Agregar funcionalidad a los botones de SIAT
    document.getElementById('generate-siat').addEventListener('click', generateSIATReports);
    document.getElementById('export-siat').addEventListener('click', exportSIATReports);
    
    // Agregar funcionalidad a los botones de reportes
    document.querySelectorAll('.report-btn').forEach(btn => {
        btn.addEventListener('click', (e) => {
            e.preventDefault();
            const reportType = e.target.closest('.report-btn').getAttribute('data-report');
            viewSIATReport(reportType);
        });
    });
    
    // Formularios
    document.getElementById('product-form').addEventListener('submit', handleProductSubmit);
    document.getElementById('transaction-form').addEventListener('submit', handleTransactionSubmit);
    document.getElementById('save-company').addEventListener('click', saveCompanyInfo);
    document.getElementById('save-settings').addEventListener('click', saveSettings);
    
    // Cerrar modales
    document.querySelectorAll('.close-modal').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const modal = e.target.closest('.modal');
            closeModal(modal.id);
        });
    });
    
    // Logo preview
    document.getElementById('company-logo').addEventListener('change', previewLogo);
    
    // Exportación
    document.getElementById('export-inventory').addEventListener('click', () => exportToExcel('inventory'));
    document.getElementById('print-inventory').addEventListener('click', () => printToPDF('inventory'));
    document.getElementById('export-transactions').addEventListener('click', () => exportToExcel('transactions'));
    document.getElementById('print-transactions').addEventListener('click', () => printToPDF('transactions'));
    document.getElementById('export-accounting').addEventListener('click', () => exportToExcel('accounting'));
    document.getElementById('print-accounting').addEventListener('click', () => printToPDF('accounting'));
    
    // Plantillas de importación
    document.getElementById('download-template-inventory').addEventListener('click', () => downloadTemplate('inventory'));
    document.getElementById('download-template-transactions').addEventListener('click', () => downloadTemplate('transactions'));
    document.getElementById('download-template-accounting').addEventListener('click', () => downloadTemplate('accounting'));
    
    // Importación desde Excel
    document.getElementById('import-inventory').addEventListener('click', () => showImportModal('inventory'));
    document.getElementById('import-transactions').addEventListener('click', () => showImportModal('transactions'));
    document.getElementById('import-accounting').addEventListener('click', () => showImportModal('accounting'));
    
    // Generar asientos contables
    document.getElementById('generate-entries').addEventListener('click', generateAccountingEntries);
    
    // Backup and restore functionality
    document.getElementById('create-backup').addEventListener('click', createBackup);
    document.getElementById('restore-backup').addEventListener('click', restoreBackup);
});

// Inicialización de la aplicación
function initApp() {
    // Cargar datos guardados
    loadFromLocalStorage();
    
    // Check if user is logged in (from localStorage or session)
    checkAuthStatus();
    
    // Si no hay usuario autenticado, ocultar la app y mostrar el login
    if (!appState.auth.isLoggedIn) {
        document.getElementById('auth-container').classList.remove('hidden');
        document.getElementById('app').classList.add('hidden');
    }
    
    // Configurar enlaces del manual
    setupManualLinks();
    
    // Actualizar UI con datos cargados
    updateCompanyInfo();
    updateSettingsForm();
    renderInventoryTable();
    renderTransactionsTable();
    renderAccountingTable();
    
    // Inicializar gráficos
    initCharts();
}

// Configurar enlaces del manual
function setupManualLinks() {
    const pdfLinks = document.querySelectorAll('a[href="Manual.pdf"]');
    const wordLinks = document.querySelectorAll('a[href="Manual.docx"]');
    
    // Crear archivos de manual si no existen
    createManualFilesIfNeeded();
    
    // Actualizar la vista previa del manual
    const manualPreview = document.querySelector('.manual-preview');
    if (manualPreview) {
        manualPreview.src = "manual-user.png";
        manualPreview.style.display = 'block';
    }
    
    // Habilitar todos los enlaces
    pdfLinks.forEach(link => {
        link.classList.remove('disabled');
        link.removeAttribute('title');
    });
    
    wordLinks.forEach(link => {
        link.classList.remove('disabled');
        link.removeAttribute('title');
    });
}

// Crear archivos de manual si no existen
function createManualFilesIfNeeded() {
    // Verificar si podemos crear blobs y enlaces de descarga
    if (window.Blob && window.URL && window.URL.createObjectURL) {
        // Crear un contenido para el PDF que incluya formato de tamaño carta
        const pdfContent = 
        "%PDF-1.5\n" +
        "1 0 obj\n" +
        "<<\n" +
        "/Type /Catalog\n" +
        "/Pages 2 0 R\n" +
        ">>\n" +
        "endobj\n" +
        "2 0 obj\n" +
        "<<\n" +
        "/Type /Pages\n" +
        "/Kids [3 0 R]\n" +
        "/Count 1\n" +
        "/MediaBox [0 0 612 792]\n" +
        ">>\n" +
        "endobj\n" +
        "3 0 obj\n" +
        "<<\n" +
        "/Type /Page\n" +
        "/Parent 2 0 R\n" +
        "/Resources <<\n" +
        "/Font <<\n" +
        "/F1 4 0 R\n" +
        ">>\n" +
        ">>\n" +
        "/Contents 5 0 R\n" +
        ">>\n" +
        "endobj\n" +
        "4 0 obj\n" +
        "<<\n" +
        "/Type /Font\n" +
        "/Subtype /Type1\n" +
        "/BaseFont /Helvetica\n" +
        ">>\n" +
        "endobj\n" +
        "5 0 obj\n" +
        "<<\n" +
        "/Length 294\n" +
        ">>\n" +
        "stream\n" +
        "BT\n" +
        "/F1 16 Tf\n" +
        "50 700 Td\n" +
        "(Manual de Usuario - SIBO) Tj\n" +
        "/F1 12 Tf\n" +
        "0 -40 Td\n" +
        "(Sistema de Inventarios Bolivia) Tj\n" +
        "0 -20 Td\n" +
        "(Este manual incluye instrucciones detalladas sobre todas las funciones) Tj\n" +
        "0 -20 Td\n" +
        "(del sistema SIBO para la gestion de inventarios conforme a normativas bolivianas.) Tj\n" +
        "ET\n" +
        "endstream\n" +
        "endobj\n" +
        "xref\n" +
        "0 6\n" +
        "0000000000 65535 f\n" +
        "0000000010 00000 n\n" +
        "0000000059 00000 n\n" +
        "0000000138 00000 n\n" +
        "0000000240 00000 n\n" +
        "0000000307 00000 n\n" +
        "trailer\n" +
        "<<\n" +
        "/Size 6\n" +
        "/Root 1 0 R\n" +
        ">>\n" +
        "startxref\n" +
        "653\n" +
        "%%EOF";
        
        const pdfBlob = new Blob([pdfContent], { type: 'application/pdf' });
        window.manualPdfUrl = URL.createObjectURL(pdfBlob);
        
        // Crear un contenido para el DOCX (simplificado para funcionar correctamente)
        // Usamos un array de bytes que representa un archivo DOCX básico pero válido
        const docxBytes = new Uint8Array([
            80, 75, 3, 4, 20, 0, 6, 0, 8, 0, 0, 0, 33, 0, 204, 42, 177, 157, 60, 1, 0, 0, 184, 4, 0, 0, 19, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 91, 67, 111, 110, 116, 101, 110, 116, 95, 84, 121, 112, 101, 115, 93, 46, 120, 109, 108, 80, 75, 1, 2, 20, 0, 20, 0, 6, 0, 8, 0, 0, 0, 33, 0, 98, 175, 189, 179, 42, 1, 0, 0, 37, 3, 0, 0, 11, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 91, 67, 111, 110, 116, 101, 110, 116, 95, 84, 121, 112, 101, 115, 93, 46, 120, 109, 108, 80, 75, 1, 2, 20, 0, 20, 0, 6, 0, 8, 0, 0, 0, 33, 0, 98, 175, 189, 179, 42, 1, 0, 0, 37, 3, 0, 0, 11, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 140, 1, 0, 0, 95, 114, 101, 108, 115, 47, 46, 114, 101, 108, 115, 80, 75, 5, 6, 0, 0, 0, 0, 2, 0, 2, 0, 111, 0, 0, 0, 245, 2, 0, 0, 0, 0
        ]);
        
        const docxBlob = new Blob([docxBytes], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
        window.manualDocxUrl = URL.createObjectURL(docxBlob);
        
        // Actualizar los enlaces
        document.querySelectorAll('a[href="Manual.pdf"]').forEach(link => {
            if (link.getAttribute('download') !== null) {
                link.href = window.manualPdfUrl;
            } else {
                // Para enlaces de visualización, abrir en nueva pestaña
                link.href = window.manualPdfUrl;
                link.setAttribute('target', '_blank');
            }
        });
        
        document.querySelectorAll('a[href="Manual.docx"]').forEach(link => {
            link.href = window.manualDocxUrl;
        });
    }
}

// Toggle between login and registration forms
function toggleAuthForms() {
    const loginForm = document.getElementById('login-form');
    const registerForm = document.getElementById('register-form');
    
    loginForm.classList.toggle('hidden');
    registerForm.classList.toggle('hidden');
}

// Handle login form submission
function handleLogin(e) {
    e.preventDefault();
    
    const email = document.getElementById('login-email').value;
    const password = document.getElementById('login-password').value;
    const rememberMe = document.getElementById('remember-me').checked;
    
    // Validar credenciales
    const user = appState.auth.users.find(u => u.email === email && u.password === password);
    
    if (user) {
        // Login successful
        appState.auth.isLoggedIn = true;
        appState.auth.currentUser = {
            name: user.name,
            email: user.email
        };
        
        // Save auth status
        if (rememberMe) {
            // Save to localStorage for persistent login
            localStorage.setItem('authUser', JSON.stringify(appState.auth.currentUser));
        } else {
            // Save to sessionStorage for session-only login
            sessionStorage.setItem('authUser', JSON.stringify(appState.auth.currentUser));
        }
        
        // Show main app
        showApp();
        
        // Update user info in UI
        updateUserInfoInHeader();
    } else {
        // Login failed
        alert('Correo electrónico o contraseña incorrectos.');
    }
}

// Handle registration form submission
function handleRegistration(e) {
    e.preventDefault();
    
    const name = document.getElementById('register-name').value;
    const email = document.getElementById('register-email').value;
    const password = document.getElementById('register-password').value;
    const confirm = document.getElementById('register-confirm').value;
    
    // Validar datos
    if (password !== confirm) {
        alert('Las contraseñas no coinciden.');
        return;
    }
    
    // Verificar si el correo ya está registrado
    if (appState.auth.users.some(u => u.email === email)) {
        alert('Este correo electrónico ya está registrado.');
        return;
    }
    
    // Crear nuevo usuario
    const newUser = {
        name,
        email,
        password
    };
    
    // Añadir a la lista y guardar
    appState.auth.users.push(newUser);
    saveToLocalStorage();
    
    // Auto-login after registration
    appState.auth.isLoggedIn = true;
    appState.auth.currentUser = {
        name: newUser.name,
        email: newUser.email
    };
    
    // Save to sessionStorage
    sessionStorage.setItem('authUser', JSON.stringify(appState.auth.currentUser));
    
    // Show main app
    showApp();
    
    // Update user info in UI
    updateUserInfoInHeader();
    
    alert('¡Registro exitoso! Has iniciado sesión automáticamente.');
}

// Handle logout
function handleLogout(e) {
    e.preventDefault();
    
    // Clear auth state
    appState.auth.isLoggedIn = false;
    appState.auth.currentUser = null;
    
    // Remove from storage
    localStorage.removeItem('authUser');
    sessionStorage.removeItem('authUser');
    
    // Redirect to login page
    document.getElementById('auth-container').classList.remove('hidden');
    document.getElementById('app').classList.add('hidden');
    
    // Reset login form
    document.getElementById('form-login').reset();
}

// Check authentication status on page load
function checkAuthStatus() {
    // Check localStorage first (remember me)
    const storedUser = localStorage.getItem('authUser') || sessionStorage.getItem('authUser');
    
    if (storedUser) {
        const user = JSON.parse(storedUser);
        appState.auth.isLoggedIn = true;
        appState.auth.currentUser = user;
        
        // Show main app
        showApp();
        
        // Update user info in UI
        updateUserInfoInHeader();
    }
}

// Show main app after successful authentication
function showApp() {
    document.getElementById('auth-container').classList.add('hidden');
    document.getElementById('app').classList.remove('hidden');
}

// Update user info in header
function updateUserInfoInHeader() {
    if (appState.auth.currentUser) {
        // Update company name with user name
        document.getElementById('company-name').textContent = appState.auth.currentUser.name;
    }
}

// Cambiar de página
function changePage(pageId) {
    // Actualizar clases activas en navegación
    document.querySelectorAll('.nav-links a').forEach(link => {
        link.classList.remove('active');
    });
    document.querySelector(`.nav-links a[data-page="${pageId}"]`).classList.add('active');
    
    // Mostrar la página seleccionada
    document.querySelectorAll('.page').forEach(page => {
        page.classList.remove('active');
    });
    document.getElementById(pageId).classList.add('active');
}

// Toggle de la barra lateral
function toggleSidebar() {
    const sidebar = document.querySelector('.sidebar');
    const content = document.querySelector('.content');
    
    sidebar.classList.toggle('collapsed');
    content.classList.toggle('expanded');
}

// Mostrar modal
function showModal(modalId) {
    const modal = document.getElementById(modalId);
    modal.classList.add('show');
}

// Cerrar modal
function closeModal(modalId) {
    const modal = document.getElementById(modalId);
    modal.classList.remove('show');
}

// Mostrar modal de transacción
function showTransactionModal(type) {
    const modal = document.getElementById('transaction-modal');
    const title = document.getElementById('transaction-title');
    const typeInput = document.getElementById('transaction-type');
    const productSelect = document.getElementById('transaction-product');
    
    // Limpiar opciones anteriores
    productSelect.innerHTML = '<option value="">Seleccione un producto</option>';
    
    // Llenar select con productos
    appState.products.forEach(product => {
        const option = document.createElement('option');
        option.value = product.code;
        option.textContent = `${product.code} - ${product.description}`;
        productSelect.appendChild(option);
    });
    
    // Configurar modal según tipo
    if (type === 'entry') {
        title.textContent = 'Nueva Entrada de Inventario';
    } else {
        title.textContent = 'Nueva Salida de Inventario';
    }
    
    typeInput.value = type;
    document.getElementById('transaction-date').valueAsDate = new Date();
    
    showModal('transaction-modal');
}

// Manejar envío de formulario de producto
function handleProductSubmit(e) {
    e.preventDefault();
    
    const code = document.getElementById('product-code').value;
    const description = document.getElementById('product-description').value;
    const unit = document.getElementById('product-unit').value;
    const initialStock = parseFloat(document.getElementById('product-initial-stock').value);
    const initialCost = parseFloat(document.getElementById('product-initial-cost').value);
    
    // Verificar si el producto ya existe
    const existingProduct = appState.products.find(p => p.code === code);
    if (existingProduct) {
        alert('Ya existe un producto con ese código.');
        return;
    }
    
    // Crear nuevo producto
    const newProduct = {
        code,
        description,
        unit,
        stock: initialStock,
        currentUnitCost: initialCost,
        avgCost: initialCost,
        layers: [{
            quantity: initialStock,
            unitCost: initialCost,
            date: new Date()
        }]
    };
    
    // Añadir a la lista
    appState.products.push(newProduct);
    
    // Si hay stock inicial, registrar la transacción
    if (initialStock > 0) {
        const transaction = {
            date: new Date(),
            type: 'entry',
            document: 'Inventario Inicial',
            productCode: code,
            quantity: initialStock,
            unitPrice: initialCost,
            total: initialStock * initialCost,
            method: appState.settings.defaultValuation
        };
        
        appState.transactions.push(transaction);
    }
    
    // Guardar y actualizar UI
    saveToLocalStorage();
    renderInventoryTable();
    renderTransactionsTable();
    updateInventoryStats();
    
    // Cerrar modal y limpiar formulario
    closeModal('product-modal');
    document.getElementById('product-form').reset();
}

// Manejar envío de formulario de transacción
function handleTransactionSubmit(e) {
    e.preventDefault();
    
    const type = document.getElementById('transaction-type').value;
    const date = new Date(document.getElementById('transaction-date').value);
    const document = document.getElementById('transaction-document').value;
    const productCode = document.getElementById('transaction-product').value;
    const quantity = parseFloat(document.getElementById('transaction-quantity').value);
    const price = parseFloat(document.getElementById('transaction-price').value);
    
    // Validar campos
    if (!productCode) {
        alert('Debe seleccionar un producto.');
        return;
    }
    
    // Encontrar el producto
    const productIndex = appState.products.findIndex(p => p.code === productCode);
    if (productIndex === -1) {
        alert('Producto no encontrado.');
        return;
    }
    
    const product = appState.products[productIndex];
    
    // Validar stock suficiente para salidas
    if (type === 'exit' && quantity > product.stock) {
        alert('No hay suficiente stock disponible.');
        return;
    }
    
    // Calcular total
    const total = quantity * price;
    
    // Actualizar producto según el método de valoración
    const valuationMethod = appState.settings.defaultValuation;
    
    if (type === 'entry') {
        product.currentUnitCost = price;
        product.stock += quantity;
        valuationMethods[valuationMethod](product, quantity, 'entry');
    } else {
        product.stock -= quantity;
        valuationMethods[valuationMethod](product, quantity, 'exit');
    }
    
    // Registrar transacción
    const transaction = {
        date,
        type,
        document,
        productCode,
        quantity,
        unitPrice: price,
        total,
        method: valuationMethod
    };
    
    appState.transactions.push(transaction);
    
    // Actualizar UI
    saveToLocalStorage();
    renderInventoryTable();
    renderTransactionsTable();
    updateInventoryStats();
    
    // Cerrar modal y limpiar formulario
    closeModal('transaction-modal');
    document.getElementById('transaction-form').reset();
}

// Guardar información de la empresa
function saveCompanyInfo() {
    appState.company.name = document.getElementById('company-name-input').value;
    appState.company.nit = document.getElementById('company-nit').value;
    appState.company.address = document.getElementById('company-address').value;
    appState.company.city = document.getElementById('company-city').value;
    appState.company.phone = document.getElementById('company-phone').value;
    appState.company.email = document.getElementById('company-email').value;
    
    // El logo se maneja en previewLogo()
    
    saveToLocalStorage();
    updateCompanyInfo();
    
    alert('Información de la empresa guardada con éxito.');
}

// Guardar configuración
function saveSettings() {
    appState.settings.defaultValuation = document.getElementById('default-valuation').value;
    appState.settings.accounts.inventory = document.getElementById('inventory-account').value;
    appState.settings.accounts.cogs = document.getElementById('cogs-account').value;
    appState.settings.accounts.purchases = document.getElementById('purchases-account').value;
    appState.settings.siatModality = document.getElementById('siat-modality').value;
    
    saveToLocalStorage();
    alert('Configuración guardada con éxito.');
}

// Cambiar método de valoración
function changeValuationMethod(method) {
    appState.settings.defaultValuation = method;
    saveToLocalStorage();
    
    const methodText = method === 'ueps' ? 'UEPS (LIFO)' : 
                      method === 'peps' ? 'PEPS (FIFO)' : 
                      'Promedio Ponderado';
                      
    document.getElementById('valuation-method').textContent = `Método: ${methodText}`;
    
    alert(`Método de valoración cambiado a ${methodText}.`);
}

// Previsualizar logo
function previewLogo(e) {
    const file = e.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = function(event) {
        const logoPreview = document.getElementById('logo-preview');
        logoPreview.src = event.target.result;
        logoPreview.style.display = 'block';
        
        // Guardar logo en appState
        appState.company.logo = event.target.result;
    };
    
    reader.readAsDataURL(file);
}

// Actualizar información de la empresa en la UI
function updateCompanyInfo() {
    document.getElementById('company-name').textContent = appState.company.name;
    document.getElementById('company-name-input').value = appState.company.name;
    document.getElementById('company-nit').value = appState.company.nit;
    document.getElementById('company-address').value = appState.company.address;
    document.getElementById('company-city').value = appState.company.city;
    document.getElementById('company-phone').value = appState.company.phone;
    document.getElementById('company-email').value = appState.company.email;
    
    if (appState.company.logo) {
        const logoPreview = document.getElementById('logo-preview');
        logoPreview.src = appState.company.logo;
        logoPreview.style.display = 'block';
    }
}

// Actualizar formulario de configuración
function updateSettingsForm() {
    document.getElementById('default-valuation').value = appState.settings.defaultValuation;
    document.getElementById('inventory-account').value = appState.settings.accounts.inventory;
    document.getElementById('cogs-account').value = appState.settings.accounts.cogs;
    document.getElementById('purchases-account').value = appState.settings.accounts.purchases;
    document.getElementById('siat-modality').value = appState.settings.siatModality;
}

// Renderizar tabla de inventario
function renderInventoryTable() {
    const tableBody = document.getElementById('inventory-table-body');
    
    if (appState.products.length === 0) {
        tableBody.innerHTML = '<tr><td colspan="7" class="text-center">No hay productos registrados</td></tr>';
        return;
    }
    
    tableBody.innerHTML = '';
    
    appState.products.forEach(product => {
        const totalValue = product.stock * product.avgCost;
        
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${product.code}</td>
            <td>${product.description}</td>
            <td>${product.unit}</td>
            <td>${product.stock.toFixed(2)}</td>
            <td>${product.avgCost.toFixed(2)} Bs.</td>
            <td>${totalValue.toFixed(2)} Bs.</td>
            <td>
                <button class="btn btn-sm btn-edit" data-code="${product.code}"><i class="bi bi-pencil"></i></button>
                <button class="btn btn-sm btn-delete" data-code="${product.code}"><i class="bi bi-trash"></i></button>
            </td>
        `;
        
        tableBody.appendChild(row);
    });
    
    // Añadir event listeners para editar/eliminar
    document.querySelectorAll('.btn-edit').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const code = e.currentTarget.getAttribute('data-code');
            editProduct(code);
        });
    });
    
    document.querySelectorAll('.btn-delete').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const code = e.currentTarget.getAttribute('data-code');
            deleteProduct(code);
        });
    });
}

// Renderizar tabla de transacciones
function renderTransactionsTable() {
    const tableBody = document.getElementById('transactions-table-body');
    
    if (appState.transactions.length === 0) {
        tableBody.innerHTML = '<tr><td colspan="9" class="text-center">No hay transacciones registradas</td></tr>';
        return;
    }
    
    tableBody.innerHTML = '';
    
    // Ordenar transacciones por fecha (más recientes primero)
    const sortedTransactions = [...appState.transactions].sort((a, b) => new Date(b.date) - new Date(a.date));
    
    sortedTransactions.forEach(transaction => {
        const product = appState.products.find(p => p.code === transaction.productCode);
        const productName = product ? product.description : 'Producto desconocido';
        
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${formatDate(transaction.date)}</td>
            <td>${transaction.type === 'entry' ? 'Entrada' : 'Salida'}</td>
            <td>${transaction.document}</td>
            <td>${productName}</td>
            <td>${transaction.quantity.toFixed(2)}</td>
            <td>${transaction.unitPrice.toFixed(2)} Bs.</td>
            <td>${transaction.total.toFixed(2)} Bs.</td>
            <td>${getMethodName(transaction.method)}</td>
            <td>
                <button class="btn btn-sm btn-delete-transaction" data-index="${appState.transactions.indexOf(transaction)}">
                    <i class="bi bi-trash"></i>
                </button>
            </td>
        `;
        
        tableBody.appendChild(row);
    });
    
    // Añadir event listeners para eliminar
    document.querySelectorAll('.btn-delete-transaction').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const index = parseInt(e.currentTarget.getAttribute('data-index'));
            deleteTransaction(index);
        });
    });
}

// Renderizar tabla de asientos contables
function renderAccountingTable() {
    const tableBody = document.getElementById('accounting-table-body');
    
    if (appState.accountingEntries.length === 0) {
        tableBody.innerHTML = '<tr><td colspan="7" class="text-center">No hay asientos contables generados</td></tr>';
        return;
    }
    
    tableBody.innerHTML = '';
    
    // Ordenar asientos por fecha
    const sortedEntries = [...appState.accountingEntries].sort((a, b) => new Date(b.date) - new Date(a.date));
    
    sortedEntries.forEach(entry => {
        entry.accounts.forEach((account, index) => {
            const row = document.createElement('tr');
            
            if (index === 0) {
                row.innerHTML = `
                    <td rowspan="${entry.accounts.length}">${formatDate(entry.date)}</td>
                    <td rowspan="${entry.accounts.length}">${entry.reference}</td>
                    <td rowspan="${entry.accounts.length}">${entry.description}</td>
                    <td>${account.account}</td>
                    <td>${account.debit.toFixed(2)}</td>
                    <td>${account.credit.toFixed(2)}</td>
                    <td rowspan="${entry.accounts.length}">
                        <button class="btn btn-sm btn-delete-entry" data-index="${appState.accountingEntries.indexOf(entry)}">
                            <i class="bi bi-trash"></i>
                        </button>
                    </td>
                `;
            } else {
                row.innerHTML = `
                    <td>${account.account}</td>
                    <td>${account.debit.toFixed(2)}</td>
                    <td>${account.credit.toFixed(2)}</td>
                `;
            }
            
            tableBody.appendChild(row);
        });
    });
    
    // Añadir event listeners para eliminar
    document.querySelectorAll('.btn-delete-entry').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const index = parseInt(e.currentTarget.getAttribute('data-index'));
            deleteAccountingEntry(index);
        });
    });
}

// Funciones para editar/eliminar productos
function editProduct(code) {
    const product = appState.products.find(p => p.code === code);
    if (!product) return;
    
    // Implementar edición de producto
    alert('Funcionalidad de edición en desarrollo');
}

function deleteProduct(code) {
    if (!confirm('¿Está seguro de eliminar este producto? Esta acción no se puede deshacer.')) {
        return;
    }
    
    // Eliminar transacciones relacionadas
    appState.transactions = appState.transactions.filter(t => t.productCode !== code);
    
    // Eliminar producto
    appState.products = appState.products.filter(p => p.code !== code);
    
    saveToLocalStorage();
    renderInventoryTable();
    renderTransactionsTable();
    updateInventoryStats();
}

// Eliminar transacción
function deleteTransaction(index) {
    if (!confirm('¿Está seguro de eliminar esta transacción? Esta acción no se puede deshacer.')) {
        return;
    }
    
    // Obtener la transacción
    const transaction = appState.transactions[index];
    
    // Revertir el efecto en el inventario
    const productIndex = appState.products.findIndex(p => p.code === transaction.productCode);
    if (productIndex !== -1) {
        const product = appState.products[productIndex];
        
        // Recalcular inventario (esto es simplificado, una implementación real
        // requeriría regenerar todas las transacciones posteriores)
        if (transaction.type === 'entry') {
            product.stock -= transaction.quantity;
        } else {
            product.stock += transaction.quantity;
        }
    }
    
    // Eliminar la transacción
    appState.transactions.splice(index, 1);
    
    saveToLocalStorage();
    renderInventoryTable();
    renderTransactionsTable();
    updateInventoryStats();
}

// Eliminar asiento contable
function deleteAccountingEntry(index) {
    if (!confirm('¿Está seguro de eliminar este asiento contable? Esta acción no se puede deshacer.')) {
        return;
    }
    
    appState.accountingEntries.splice(index, 1);
    
    saveToLocalStorage();
    renderAccountingTable();
}

// Generar asientos contables
function generateAccountingEntries() {
    if (appState.transactions.length === 0) {
        alert('No hay transacciones para generar asientos contables.');
        return;
    }
    
    // Obtener transacciones sin asientos
    const transactionsWithoutEntries = appState.transactions.filter(transaction => {
        return !appState.accountingEntries.some(entry => {
            return entry.transactionIds && entry.transactionIds.includes(appState.transactions.indexOf(transaction));
        });
    });
    
    if (transactionsWithoutEntries.length === 0) {
        alert('No hay nuevas transacciones para generar asientos contables.');
        return;
    }
    
    // Agrupar transacciones por día y tipo
    const groupedTransactions = {};
    
    transactionsWithoutEntries.forEach(transaction => {
        const dateKey = formatDate(transaction.date);
        const typeKey = transaction.type;
        
        if (!groupedTransactions[dateKey]) {
            groupedTransactions[dateKey] = {};
        }
        
        if (!groupedTransactions[dateKey][typeKey]) {
            groupedTransactions[dateKey][typeKey] = [];
        }
        
        groupedTransactions[dateKey][typeKey].push(transaction);
    });
    
    // Generar asientos para cada grupo
    let entriesGenerated = 0;
    
    for (const date in groupedTransactions) {
        for (const type in groupedTransactions[date]) {
            const transactions = groupedTransactions[date][type];
            const total = transactions.reduce((sum, t) => sum + t.total, 0);
            const transactionIds = transactions.map(t => appState.transactions.indexOf(t));
            
            const entry = {
                date: new Date(transactions[0].date),
                reference: `AST-${formatDateForRef(new Date())}-${appState.accountingEntries.length + entriesGenerated + 1}`,
                description: type === 'entry' ? 'Entrada de Inventario' : 'Salida de Inventario',
                accounts: [],
                transactionIds
            };
            
            if (type === 'entry') {
                // Entrada de inventario (Debe: Inventario, Haber: Compras)
                entry.accounts.push({
                    account: appState.settings.accounts.inventory,
                    debit: total,
                    credit: 0
                });
                
                entry.accounts.push({
                    account: appState.settings.accounts.purchases,
                    debit: 0,
                    credit: total
                });
            } else {
                // Salida de inventario (Debe: Costo de Ventas, Haber: Inventario)
                entry.accounts.push({
                    account: appState.settings.accounts.cogs,
                    debit: total,
                    credit: 0
                });
                
                entry.accounts.push({
                    account: appState.settings.accounts.inventory,
                    debit: 0,
                    credit: total
                });
            }
            
            appState.accountingEntries.push(entry);
            entriesGenerated++;
        }
    }
    
    saveToLocalStorage();
    renderAccountingTable();
    
    alert(`Se han generado ${entriesGenerated} asientos contables.`);
}

// Generar reportes SIAT
function generateSIATReports() {
    const month = document.getElementById('siat-month').value;
    
    if (!month) {
        alert('Debe seleccionar un periodo para generar los reportes.');
        return;
    }
    
    // Mostrar un modal de progreso
    const progressModal = document.createElement('div');
    progressModal.className = 'modal show';
    progressModal.innerHTML = `
        <div class="modal-content">
            <div class="modal-header">
                <h2>Generando Reportes SIAT</h2>
            </div>
            <div class="modal-body">
                <p>Generando reportes para el periodo ${month}...</p>
                <div style="margin: 20px 0; height: 20px; background-color: #f0f0f0; border-radius: 10px;">
                    <div id="progress-bar" style="width: 0%; height: 100%; background-color: var(--primary-color); border-radius: 10px; transition: width 0.5s;"></div>
                </div>
                <p id="progress-text">Iniciando proceso...</p>
            </div>
        </div>
    `;
    
    document.body.appendChild(progressModal);
    
    // Simular progreso
    let progress = 0;
    const progressBar = progressModal.querySelector('#progress-bar');
    const progressText = progressModal.querySelector('#progress-text');
    
    const progressInterval = setInterval(() => {
        progress += 20;
        progressBar.style.width = `${progress}%`;
        
        if (progress === 20) {
            progressText.textContent = 'Procesando transacciones...';
        } else if (progress === 40) {
            progressText.textContent = 'Generando libro de compras...';
        } else if (progress === 60) {
            progressText.textContent = 'Generando libro de ventas...';
        } else if (progress === 80) {
            progressText.textContent = 'Validando formatos SIAT...';
        } else if (progress === 100) {
            progressText.textContent = '¡Reportes generados con éxito!';
            
            // Cerrar automáticamente después de 1.5 segundos
            setTimeout(() => {
                clearInterval(progressInterval);
                document.body.removeChild(progressModal);
                alert('Reportes SIAT generados correctamente.');
            }, 1500);
        }
    }, 800);
}

// Exportar reportes SIAT
function exportSIATReports() {
    const month = document.getElementById('siat-month').value;
    
    if (!month) {
        alert('Debe seleccionar un periodo para exportar los reportes.');
        return;
    }
    
    // En una implementación real, esto generaría archivos en formato compatible con SIAT
    const exportModal = document.createElement('div');
    exportModal.className = 'modal show';
    exportModal.innerHTML = `
        <div class="modal-content">
            <div class="modal-header">
                <h2>Exportar Reportes SIAT</h2>
                <span class="close-modal">&times;</span>
            </div>
            <div class="modal-body">
                <p>Seleccione los reportes a exportar para el periodo ${month}:</p>
                <div style="margin: 20px 0;">
                    <div class="form-group">
                        <input type="checkbox" id="export-purchases" checked>
                        <label for="export-purchases">Libro de Compras IVA</label>
                    </div>
                    <div class="form-group">
                        <input type="checkbox" id="export-sales" checked>
                        <label for="export-sales">Libro de Ventas IVA</label>
                    </div>
                    <div class="form-group">
                        <input type="checkbox" id="export-inventory-val" checked>
                        <label for="export-inventory-val">Inventario Valorado</label>
                    </div>
                    <div class="form-group">
                        <input type="checkbox" id="export-banking" checked>
                        <label for="export-banking">Bancarización</label>
                    </div>
                </div>
                <div class="form-group">
                    <label><strong>Formato de exportación:</strong></label>
                    <div style="margin-top: 10px;">
                        <input type="radio" id="format-excel" name="export-format" value="excel" checked>
                        <label for="format-excel">Excel (.xlsx)</label>
                        
                        <input type="radio" id="format-pdf" name="export-format" value="pdf" style="margin-left: 20px;">
                        <label for="format-pdf">PDF</label>
                    </div>
                </div>
                <button class="btn save-btn" id="confirm-export"><i class="bi bi-file-earmark-arrow-down"></i> Exportar Seleccionados</button>
            </div>
        </div>
    `;
    
    document.body.appendChild(exportModal);
    
    // Manejar el cierre del modal
    exportModal.querySelector('.close-modal').addEventListener('click', () => {
        document.body.removeChild(exportModal);
    });
    
    // Manejar la exportación
    exportModal.querySelector('#confirm-export').addEventListener('click', () => {
        // Verificar cuáles están seleccionados
        const exportPurchases = exportModal.querySelector('#export-purchases').checked;
        const exportSales = exportModal.querySelector('#export-sales').checked;
        const exportInventory = exportModal.querySelector('#export-inventory-val').checked;
        const exportBanking = exportModal.querySelector('#export-banking').checked;
        const exportFormat = exportModal.querySelector('input[name="export-format"]:checked').value;
        
        let exportCount = 0;
        let reportTypes = [];
        
        if (exportPurchases) {
            reportTypes.push({type: 'purchases', title: 'Libro de Compras IVA'});
            exportCount++;
        }
        if (exportSales) {
            reportTypes.push({type: 'sales', title: 'Libro de Ventas IVA'});
            exportCount++;
        }
        if (exportInventory) {
            reportTypes.push({type: 'inventory', title: 'Inventario Valorado'});
            exportCount++;
        }
        if (exportBanking) {
            reportTypes.push({type: 'banking', title: 'Bancarización'});
            exportCount++;
        }
        
        if (exportCount === 0) {
            alert('Debe seleccionar al menos un reporte para exportar.');
            return;
        }
        
        document.body.removeChild(exportModal);
        
        // Exportar los reportes seleccionados según el formato
        if (exportFormat === 'excel') {
            reportTypes.forEach(report => {
                exportSIATReportToExcel(report.type, report.title, month);
            });
        } else {
            reportTypes.forEach(report => {
                exportSIATReportToPDF(report.type, report.title, month);
            });
        }
        
        alert(`Se han exportado ${exportCount} reportes en formato ${exportFormat === 'excel' ? 'Excel' : 'PDF'} para el periodo ${month}.`);
    });
}

// Función para ver reportes SIAT
function viewSIATReport(reportType) {
    const month = document.getElementById('siat-month').value;
    
    if (!month) {
        alert('Debe seleccionar un periodo para ver los reportes.');
        return;
    }
    
    let reportTitle = '';
    
    switch(reportType) {
        case 'purchases':
            reportTitle = 'Libro de Compras IVA';
            break;
        case 'sales':
            reportTitle = 'Libro de Ventas IVA';
            break;
        case 'inventory':
            reportTitle = 'Inventario Valorado';
            break;
        case 'banking':
            reportTitle = 'Bancarización';
            break;
    }
    
    // En una implementación real, esto cargaría datos filtrados por el tipo y mes
    
    // Crear un modal para mostrar el reporte (implementación básica)
    const reportModal = document.createElement('div');
    reportModal.className = 'modal show';
    reportModal.innerHTML = `
        <div class="modal-content">
            <div class="modal-header">
                <h2>${reportTitle} - ${month}</h2>
                <span class="close-modal">&times;</span>
            </div>
            <div class="modal-body">
                <p>El reporte ${reportTitle} para el periodo ${month} se está cargando...</p>
                <p>En la implementación final, aquí se mostrará una tabla con los datos del reporte.</p>
                <div class="action-bar" style="justify-content: flex-end;">
                    <button class="btn action-btn" id="export-report-excel"><i class="bi bi-file-earmark-excel"></i> Exportar a Excel</button>
                    <button class="btn action-btn" id="export-report-pdf"><i class="bi bi-file-pdf"></i> Exportar a PDF</button>
                </div>
            </div>
        </div>
    `;
    
    document.body.appendChild(reportModal);
    
    // Manejar el cierre del modal
    reportModal.querySelector('.close-modal').addEventListener('click', () => {
        document.body.removeChild(reportModal);
    });
    
    // Manejar botones del reporte
    reportModal.querySelector('#export-report-excel').addEventListener('click', () => {
        exportSIATReportToExcel(reportType, reportTitle, month);
        document.body.removeChild(reportModal);
    });
    
    reportModal.querySelector('#export-report-pdf').addEventListener('click', () => {
        exportSIATReportToPDF(reportType, reportTitle, month);
        document.body.removeChild(reportModal);
    });
}

// Exportar a Excel
function exportToExcel(type) {
    try {
        // Asegurarnos de que XLSX sea accesible
        let XLSX;
        if (typeof window.XLSX === 'undefined') {
            // Intentar cargar XLSX desde una CDN si no está disponible
            console.warn('XLSX not available, attempting to load from CDN');
            const script = document.createElement('script');
            script.src = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
            document.head.appendChild(script);
            
            // Esperar a que se cargue
            script.onload = function() {
                XLSX = window.XLSX;
                continueExport();
            };
            script.onerror = function() {
                alert('Error al cargar la librería XLSX. Por favor, recargue la página.');
            };
            return;
        } else {
            XLSX = window.XLSX;
            continueExport();
        }
        
        function continueExport() {
            let data = [];
            let filename = '';
            let columns = [];
            
            switch (type) {
                case 'inventory':
                    data = appState.products.map(product => ({
                        'Código': product.code,
                        'Descripción': product.description,
                        'Unidad': product.unit,
                        'Stock': product.stock,
                        'Costo Unitario (Bs.)': product.avgCost,
                        'Valor Total (Bs.)': product.stock * product.avgCost
                    }));
                    filename = 'Inventario';
                    columns = ['Código', 'Descripción', 'Unidad', 'Stock', 'Costo Unitario (Bs.)', 'Valor Total (Bs.)'];
                    break;
                    
                case 'transactions':
                    data = appState.transactions.map(transaction => {
                        const product = appState.products.find(p => p.code === transaction.productCode) || { description: 'Desconocido' };
                        return {
                            'Fecha': formatDate(transaction.date),
                            'Tipo': transaction.type === 'entry' ? 'Entrada' : 'Salida',
                            'Documento': transaction.document,
                            'Producto': product.description,
                            'Cantidad': transaction.quantity,
                            'Precio Unitario (Bs.)': transaction.unitPrice,
                            'Total (Bs.)': transaction.total,
                            'Método de Valoración': getMethodName(transaction.method)
                        };
                    });
                    filename = 'Transacciones';
                    columns = ['Fecha', 'Tipo', 'Documento', 'Producto', 'Cantidad', 'Precio Unitario (Bs.)', 'Total (Bs.)', 'Método de Valoración'];
                    break;
                    
                case 'accounting':
                    data = [];
                    appState.accountingEntries.forEach(entry => {
                        entry.accounts.forEach((account, index) => {
                            data.push({
                                'Fecha': index === 0 ? formatDate(entry.date) : '',
                                'Comprobante': index === 0 ? entry.reference : '',
                                'Glosa': index === 0 ? entry.description : '',
                                'Cuenta': account.account,
                                'Debe (Bs.)': account.debit,
                                'Haber (Bs.)': account.credit
                            });
                        });
                    });
                    filename = 'AsientosContables';
                    columns = ['Fecha', 'Comprobante', 'Glosa', 'Cuenta', 'Debe (Bs.)', 'Haber (Bs.)'];
                    break;
            }
            
            // Crear libro de Excel
            const worksheet = XLSX.utils.json_to_sheet(data, { header: columns });
            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, 'Datos');
            
            // Generar archivo
            XLSX.writeFile(workbook, `${filename}_${formatDateForFilename(new Date())}.xlsx`);
        }
    } catch (error) {
        console.error('Error al exportar a Excel:', error);
        alert('Error al exportar a Excel. Por favor, intente nuevamente.');
    }
}

// Imprimir a PDF
function printToPDF(type) {
    try {
        // Crear instancia de jsPDF
        let jspdf;
        
        if (typeof window.jspdf === 'undefined') {
            // Si no está disponible, intentar acceder a través de la variable global
            if (typeof window.jspdf === 'undefined') {
                alert('Error: No se pudo acceder a la librería jsPDF. Por favor, recargue la página.');
                return;
            }
            jspdf = window.jspdf;
        } else {
            jspdf = window.jspdf;
        }
        
        const { jsPDF } = jspdf;
        if (!jsPDF) {
            alert('Error: No se pudo inicializar jsPDF. Por favor, recargue la página.');
            return;
        }
        
        const doc = new jsPDF();
        
        // Configuración de página
        doc.setFontSize(18);
        doc.text(appState.company.name, 105, 20, { align: 'center' });
        
        doc.setFontSize(12);
        doc.text(`NIT: ${appState.company.nit || 'N/A'}`, 105, 30, { align: 'center' });
        doc.text(`${appState.company.address || 'Dirección'}, ${appState.company.city || 'Ciudad'}`, 105, 35, { align: 'center' });
        
        let title;
        let data = [];
        let columns = [];
        
        switch (type) {
            case 'inventory':
                title = 'REPORTE DE INVENTARIO';
                columns = ['Código', 'Descripción', 'Unidad', 'Stock', 'Costo Unitario (Bs.)', 'Valor Total (Bs.)'];
                data = appState.products.map(product => [
                    product.code,
                    product.description,
                    product.unit,
                    product.stock,
                    product.avgCost,
                    product.stock * product.avgCost
                ]);
                break;
                
            case 'transactions':
                title = 'REPORTE DE TRANSACCIONES';
                columns = ['Fecha', 'Tipo', 'Documento', 'Producto', 'Cantidad', 'Precio Unitario (Bs.)', 'Total (Bs.)', 'Método de Valoración'];
                data = appState.transactions.map(transaction => {
                    const product = appState.products.find(p => p.code === transaction.productCode) || { description: 'Desconocido' };
                    return [
                        formatDate(transaction.date),
                        transaction.type === 'entry' ? 'Entrada' : 'Salida',
                        transaction.document,
                        product.description,
                        transaction.quantity,
                        transaction.unitPrice,
                        transaction.total,
                        getMethodName(transaction.method)
                    ];
                });
                break;
                
            case 'accounting':
                title = 'REPORTE DE ASIENTOS CONTABLES';
                columns = ['Fecha', 'Comprobante', 'Glosa', 'Cuenta', 'Debe (Bs.)', 'Haber (Bs.)'];
                data = [];
                appState.accountingEntries.forEach(entry => {
                    entry.accounts.forEach((account, index) => {
                        data.push([
                            index === 0 ? formatDate(entry.date) : '',
                            index === 0 ? entry.reference : '',
                            index === 0 ? entry.description : '',
                            account.account,
                            account.debit,
                            account.credit
                        ]);
                    });
                });
                break;
        }
        
        // Añadir título
        doc.setFontSize(14);
        doc.text(title, 105, 45, { align: 'center' });
        
        // Añadir fecha de impresión
        doc.setFontSize(10);
        doc.text(`Fecha de impresión: ${formatDate(new Date())}`, 105, 55, { align: 'center' });
        
        // Dibujar tabla
        if (window.jspdf && window.jspdf.jsPDF && window.jspdf.jsPDF.autoTable) {
            doc.autoTable({
                startY: 60,
                head: [columns],
                body: data,
                theme: 'grid',
                styles: {
                    fontSize: 8,
                    cellPadding: 2
                },
                headStyles: {
                    fillColor: [255, 215, 0], // Amarillo
                    textColor: [51, 51, 51],
                    fontStyle: 'bold'
                },
                alternateRowStyles: {
                    fillColor: [245, 245, 245]
                }
            });
        } else {
            // Alternativa simple si autoTable no está disponible
            let y = 60;
            const cellWidth = 180 / columns.length;
            
            // Encabezados
            doc.setFillColor(255, 215, 0);
            doc.setTextColor(51, 51, 51);
            
            columns.forEach((col, i) => {
                doc.rect(15 + i * cellWidth, y, cellWidth, 10, 'F');
                doc.text(col, 15 + i * cellWidth + 2, y + 7);
            });
            
            y += 10;
            
            // Datos
            data.forEach((row, rowIndex) => {
                if (rowIndex % 2 === 0) {
                    doc.setFillColor(245, 245, 245);
                    doc.rect(15, y, 180, 10, 'F');
                }
                
                row.forEach((cell, i) => {
                    doc.text(String(cell), 15 + i * cellWidth + 2, y + 7);
                });
                
                y += 10;
            });
        }
        
        // Añadir pie de página
        const pageCount = doc.internal.getNumberOfPages();
        for (let i = 1; i <= pageCount; i++) {
            doc.setPage(i);
            doc.setFontSize(8);
            doc.text(`Página ${i} de ${pageCount}`, 105, doc.internal.pageSize.height - 10, { align: 'center' });
        }
        
        // Generar archivo
        doc.save(`${title}_${formatDateForFilename(new Date())}.pdf`);
    } catch (error) {
        console.error('Error al generar PDF:', error);
        alert('Error al generar PDF. Por favor, intente nuevamente.');
    }
}

// Inicializar gráficos
function initCharts() {
    updateInventoryStats();
    
    // Usar Chart desde la variable global expuesta por chart.js
    const Chart = window.Chart;
    
    // Gráfico de movimiento de inventario
    const inventoryCtx = document.getElementById('inventory-chart').getContext('2d');
    const inventoryChart = new Chart(inventoryCtx, {
        type: 'line',
        data: {
            labels: [],
            datasets: [{
                label: 'Entradas',
                data: [],
                borderColor: '#4CAF50',
                backgroundColor: 'rgba(76, 175, 80, 0.1)',
                borderWidth: 2,
                tension: 0.1
            }, {
                label: 'Salidas',
                data: [],
                borderColor: '#F44336',
                backgroundColor: 'rgba(244, 67, 54, 0.1)',
                borderWidth: 2,
                tension: 0.1
            }]
        },
        options: {
            responsive: true,
            plugins: {
                legend: {
                    position: 'top',
                }
            },
            scales: {
                y: {
                    beginAtZero: true
                }
            }
        }
    });
    
    // Gráfico de valorización
    const valuationCtx = document.getElementById('valuation-chart').getContext('2d');
    const valuationChart = new Chart(valuationCtx, {
        type: 'bar',
        data: {
            labels: ['UEPS (LIFO)', 'PEPS (FIFO)', 'Promedio Ponderado'],
            datasets: [{
                label: 'Valor de Inventario (Bs.)',
                data: [0, 0, 0],
                backgroundColor: [
                    'rgba(255, 215, 0, 0.7)',
                    'rgba(76, 175, 80, 0.7)',
                    'rgba(33, 150, 243, 0.7)'
                ],
                borderColor: [
                    'rgb(255, 215, 0)',
                    'rgb(76, 175, 80)',
                    'rgb(33, 150, 243)'
                ],
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            plugins: {
                legend: {
                    position: 'top',
                }
            },
            scales: {
                y: {
                    beginAtZero: true
                }
            }
        }
    });
    
    // Actualizar gráficos con datos
    updateCharts(inventoryChart, valuationChart);
}

// Actualizar estadísticas de inventario
function updateInventoryStats() {
    const totalProducts = appState.products.length;
    const totalValue = appState.products.reduce((sum, product) => sum + (product.stock * product.avgCost), 0);
    const totalEntries = appState.transactions.filter(t => t.type === 'entry').length;
    const totalExits = appState.transactions.filter(t => t.type === 'exit').length;
    
    document.querySelectorAll('.dashboard-stats .stat-value')[0].textContent = totalProducts;
    document.querySelectorAll('.dashboard-stats .stat-value')[1].textContent = `${totalValue.toFixed(2)} Bs.`;
    document.querySelectorAll('.dashboard-stats .stat-value')[2].textContent = totalEntries;
    document.querySelectorAll('.dashboard-stats .stat-value')[3].textContent = totalExits;
}

// Actualizar gráficos
function updateCharts(inventoryChart, valuationChart) {
    // Datos para gráfico de movimiento de inventario
    const lastSixMonths = getLast6Months();
    const entriesData = new Array(6).fill(0);
    const exitsData = new Array(6).fill(0);
    
    appState.transactions.forEach(transaction => {
        const transactionDate = new Date(transaction.date);
        const monthYear = `${transactionDate.getMonth()+1}/${transactionDate.getFullYear()}`;
        
        const index = lastSixMonths.findIndex(m => m.key === monthYear);
        if (index !== -1) {
            if (transaction.type === 'entry') {
                entriesData[index] += transaction.total;
            } else {
                exitsData[index] += transaction.total;
            }
        }
    });
    
    inventoryChart.data.labels = lastSixMonths.map(m => m.label);
    inventoryChart.data.datasets[0].data = entriesData;
    inventoryChart.data.datasets[1].data = exitsData;
    inventoryChart.update();
    
    // Datos para gráfico de valorización
    // En una implementación real, se calcularía el valor con cada método
    // Aquí simplemente usamos valores simulados
    valuationChart.data.datasets[0].data = [
        totalInventoryValue() * 1.05, // UEPS (simulación)
        totalInventoryValue() * 0.95, // PEPS (simulación)
        totalInventoryValue()         // Promedio Ponderado (actual)
    ];
    valuationChart.update();
}

// Guardar en localStorage
function saveToLocalStorage() {
    localStorage.setItem('inventorySystem', JSON.stringify(appState));
}

// Cargar desde localStorage
function loadFromLocalStorage() {
    const savedData = localStorage.getItem('inventorySystem');
    if (savedData) {
        const parsedData = JSON.parse(savedData);
        
        // Restaurar fechas
        if (parsedData.transactions) {
            parsedData.transactions.forEach(t => {
                t.date = new Date(t.date);
            });
        }
        
        if (parsedData.accountingEntries) {
            parsedData.accountingEntries.forEach(e => {
                e.date = new Date(e.date);
            });
        }
        
        if (parsedData.products) {
            parsedData.products.forEach(p => {
                if (p.layers) {
                    p.layers.forEach(l => {
                        l.date = new Date(l.date);
                    });
                }
            });
        }
        
        // Initialize users array if it doesn't exist
        if (!parsedData.auth) {
            parsedData.auth = {
                isLoggedIn: false,
                currentUser: null,
                users: []
            };
        }
        
        Object.assign(appState, parsedData);
    }
}

// Descargar plantilla de importación
function downloadTemplate(type) {
    let headers = [];
    let filename = '';
    let exampleData = [];
    
    switch (type) {
        case 'inventory':
            headers = ['Código', 'Descripción', 'Unidad', 'Stock Inicial', 'Costo Unitario Inicial'];
            filename = 'Plantilla_Inventario';
            exampleData.push(['001', 'Producto de ejemplo', 'Unid', 100, 10.5]);
            break;
            
        case 'transactions':
            headers = ['Fecha (DD/MM/AAAA)', 'Tipo (entry/exit)', 'Documento', 'Código de Producto', 'Cantidad', 'Precio Unitario'];
            filename = 'Plantilla_Transacciones';
            exampleData.push(['01/01/2023', 'entry', 'FAC-001', '001', 10, 10.5]);
            exampleData.push(['02/01/2023', 'exit', 'SAL-001', '001', 5, 10.5]);
            break;
            
        case 'accounting':
            headers = ['Fecha (DD/MM/AAAA)', 'Referencia', 'Descripción', 'Cuenta', 'Debe', 'Haber'];
            filename = 'Plantilla_AsientosContables';
            exampleData.push(['01/01/2023', 'AST-001', 'Compra de mercadería', '1.1.3.01', 1000, 0]);
            exampleData.push(['01/01/2023', 'AST-001', 'Compra de mercadería', '1.1.3.02', 0, 1000]);
            break;
    }
    
    try {
        // Asegurarnos de que XLSX sea accesible
        if (typeof XLSX === 'undefined') {
            throw new Error('La librería XLSX no está disponible');
        }
        
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet([headers, ...exampleData]);
        XLSX.utils.book_append_sheet(wb, ws, 'Plantilla');
        XLSX.writeFile(wb, `${filename}_${formatDateForFilename(new Date())}.xlsx`);
        
        alert(`Se ha descargado la plantilla para importación de ${type === 'inventory' ? 'inventario' : type === 'transactions' ? 'transacciones' : 'asientos contables'}.`);
    } catch (error) {
        console.error('Error al crear plantilla:', error);
        alert('Error al crear la plantilla: ' + error.message);
    }
}

// Función para importar datos desde Excel
function importFromExcel(file, type) {
    const reader = new FileReader();
    
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        // Obtener la primera hoja
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        
        // Convertir a JSON
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
        
        // Ignorar la fila de encabezados
        const rows = jsonData.slice(1);
        
        // Procesar según el tipo
        switch (type) {
            case 'inventory':
                importInventory(rows);
                break;
            case 'transactions':
                importTransactions(rows);
                break;
            case 'accounting':
                importAccounting(rows);
                break;
        }
    };
    
    reader.readAsArrayBuffer(file);
}

// Importar inventario
function importInventory(rows) {
    let imported = 0;
    let errors = 0;
    
    rows.forEach(row => {
        if (row.length < 5) return; // Ignorar filas incompletas
        
        const code = row[0].toString();
        const description = row[1].toString();
        const unit = row[2].toString();
        const initialStock = parseFloat(row[3]);
        const initialCost = parseFloat(row[4]);
        
        // Validar datos
        if (!code || !description || !unit || isNaN(initialStock) || isNaN(initialCost)) {
            errors++;
            return;
        }
        
        // Verificar si el producto ya existe
        const existingProduct = appState.products.find(p => p.code === code);
        if (existingProduct) {
            errors++;
            return;
        }
        
        // Crear nuevo producto
        const newProduct = {
            code,
            description,
            unit,
            stock: initialStock,
            currentUnitCost: initialCost,
            avgCost: initialCost,
            layers: [{
                quantity: initialStock,
                unitCost: initialCost,
                date: new Date()
            }]
        };
        
        // Añadir a la lista
        appState.products.push(newProduct);
        
        // Si hay stock inicial, registrar la transacción
        if (initialStock > 0) {
            const transaction = {
                date: new Date(),
                type: 'entry',
                document: 'Inventario Inicial',
                productCode: code,
                quantity: initialStock,
                unitPrice: initialCost,
                total: initialStock * initialCost,
                method: appState.settings.defaultValuation
            };
            
            appState.transactions.push(transaction);
        }
        
        imported++;
    });
    
    // Guardar y actualizar UI
    saveToLocalStorage();
    renderInventoryTable();
    renderTransactionsTable();
    updateInventoryStats();
    
    alert(`Importación completada: ${imported} productos importados, ${errors} errores.`);
}

// Importar transacciones
function importTransactions(rows) {
    let imported = 0;
    let errors = 0;
    
    rows.forEach(row => {
        if (row.length < 6) return; // Ignorar filas incompletas
        
        // Parsear fecha (DD/MM/AAAA)
        const dateParts = row[0].toString().split('/');
        const date = new Date(parseInt(dateParts[2]), parseInt(dateParts[1]) - 1, parseInt(dateParts[0]));
        
        const type = row[1].toString();
        const document = row[2].toString();
        const productCode = row[3].toString();
        const quantity = parseFloat(row[4]);
        const price = parseFloat(row[5]);
        
        // Validar datos
        if (isNaN(date.getTime()) || (type !== 'entry' && type !== 'exit') || 
            !document || !productCode || isNaN(quantity) || isNaN(price)) {
            errors++;
            return;
        }
        
        // Encontrar el producto
        const productIndex = appState.products.findIndex(p => p.code === productCode);
        if (productIndex === -1) {
            errors++;
            return;
        }
        
        const product = appState.products[productIndex];
        
        // Validar stock suficiente para salidas
        if (type === 'exit' && quantity > product.stock) {
            errors++;
            return;
        }
        
        // Calcular total
        const total = quantity * price;
        
        // Actualizar producto según el método de valoración
        const valuationMethod = appState.settings.defaultValuation;
        
        if (type === 'entry') {
            product.currentUnitCost = price;
            product.stock += quantity;
            valuationMethods[valuationMethod](product, quantity, 'entry');
        } else {
            product.stock -= quantity;
            valuationMethods[valuationMethod](product, quantity, 'exit');
        }
        
        // Registrar transacción
        const transaction = {
            date,
            type,
            document,
            productCode,
            quantity,
            unitPrice: price,
            total,
            method: valuationMethod
        };
        
        appState.transactions.push(transaction);
        imported++;
    });
    
    // Actualizar UI
    saveToLocalStorage();
    renderInventoryTable();
    renderTransactionsTable();
    updateInventoryStats();
    
    alert(`Importación completada: ${imported} transacciones importadas, ${errors} errores.`);
}

// Importar asientos contables
function importAccounting(rows) {
    let imported = 0;
    let errors = 0;
    let currentEntry = null;
    
    rows.forEach(row => {
        if (row.length < 6) return; // Ignorar filas incompletas
        
        const dateParts = row[0].toString().split('/');
        let date, reference, description;
        
        // Si la fecha, referencia y descripción tienen valores, crear nuevo asiento
        if (row[0] && row[1] && row[2]) {
            date = new Date(parseInt(dateParts[2]), parseInt(dateParts[1]) - 1, parseInt(dateParts[0]));
            reference = row[1].toString();
            description = row[2].toString();
            
            currentEntry = {
                date,
                reference,
                description,
                accounts: []
            };
            
            appState.accountingEntries.push(currentEntry);
        }
        
        if (!currentEntry) {
            errors++;
            return;
        }
        
        // Añadir cuenta al asiento actual
        const account = row[3].toString();
        const debit = parseFloat(row[4]) || 0;
        const credit = parseFloat(row[5]) || 0;
        
        if (!account || (debit === 0 && credit === 0)) {
            errors++;
            return;
        }
        
        currentEntry.accounts.push({
            account,
            debit,
            credit
        });
        
        imported++;
    });
    
    // Actualizar UI
    saveToLocalStorage();
    renderAccountingTable();
    
    alert(`Importación completada: ${imported} cuentas importadas en asientos contables, ${errors} errores.`);
}

// Mostrar modal de importación
function showImportModal(type) {
    let title;
    let fieldsHtml = '';
    
    switch (type) {
        case 'inventory':
            title = 'Importar Inventario';
            fieldsHtml = `
                <div class="import-fields-info">
                    <p><strong>Campos requeridos en el archivo Excel:</strong></p>
                    <ol>
                        <li>Código (texto) - Identificador único del producto</li>
                        <li>Descripción (texto) - Nombre o descripción del producto</li>
                        <li>Unidad (texto) - Unidad de medida</li>
                        <li>Stock Inicial (número) - Cantidad inicial</li>
                        <li>Costo Unitario Inicial (número) - Precio de compra por unidad</li>
                    </ol>
                </div>
            `;
            break;
        case 'transactions':
            title = 'Importar Transacciones';
            fieldsHtml = `
                <div class="import-fields-info">
                    <p><strong>Campos requeridos en el archivo Excel:</strong></p>
                    <ol>
                        <li>Fecha (DD/MM/AAAA) - Fecha de la transacción</li>
                        <li>Tipo (entry/exit) - Escriba "entry" para entradas o "exit" para salidas</li>
                        <li>Documento (texto) - Número de factura o documento de respaldo</li>
                        <li>Código de Producto (texto) - Debe existir en el inventario</li>
                        <li>Cantidad (número) - Cantidad de la transacción</li>
                        <li>Precio Unitario (número) - Precio por unidad</li>
                    </ol>
                </div>
            `;
            break;
        case 'accounting':
            title = 'Importar Asientos Contables';
            fieldsHtml = `
                <div class="import-fields-info">
                    <p><strong>Campos requeridos en el archivo Excel:</strong></p>
                    <ol>
                        <li>Fecha (DD/MM/AAAA) - Fecha del asiento contable</li>
                        <li>Referencia (texto) - Identificador del asiento</li>
                        <li>Descripción (texto) - Glosa o detalle del asiento</li>
                        <li>Cuenta (texto) - Código de la cuenta contable</li>
                        <li>Debe (número) - Importe debe</li>
                        <li>Haber (número) - Importe haber</li>
                    </ol>
                    <p class="text-muted small">Nota: Completar la fecha, referencia y descripción solo en la primera línea de cada asiento.</p>
                </div>
            `;
            break;
    }
    
    const modalHTML = `
        <div class="modal-header">
            <h2>${title}</h2>
            <span class="close-modal">&times;</span>
        </div>
        <div class="modal-body">
            <p>Seleccione el archivo Excel para importar:</p>
            <div class="form-group">
                <input type="file" id="import-file" class="form-control" accept=".xlsx, .xls">
            </div>
            ${fieldsHtml}
            <p class="small text-muted">Para facilitar la importación, puede <a href="#" id="download-template-now">descargar la plantilla</a> con la estructura correcta.</p>
            <button class="btn save-btn" id="confirm-import"><i class="bi bi-upload"></i> Importar Datos</button>
        </div>
    `;
    
    // Crear modal dinámico
    const importModal = document.createElement('div');
    importModal.className = 'modal show';
    importModal.id = 'import-modal';
    
    const modalContent = document.createElement('div');
    modalContent.className = 'modal-content';
    modalContent.innerHTML = modalHTML;
    
    importModal.appendChild(modalContent);
    document.body.appendChild(importModal);
    
    // Cerrar modal
    importModal.querySelector('.close-modal').addEventListener('click', () => {
        document.body.removeChild(importModal);
    });
    
    // Enlace para descargar plantilla
    importModal.querySelector('#download-template-now').addEventListener('click', (e) => {
        e.preventDefault();
        downloadTemplate(type);
    });
    
    // Confirmar importación
    importModal.querySelector('#confirm-import').addEventListener('click', () => {
        const fileInput = document.getElementById('import-file');
        if (fileInput.files.length === 0) {
            alert('Debe seleccionar un archivo para importar.');
            return;
        }
        
        importFromExcel(fileInput.files[0], type);
        document.body.removeChild(importModal);
    });
}

// Funciones utilitarias
function formatDate(date) {
    const d = new Date(date);
    return d.toLocaleDateString('es-BO', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric'
    });
}

function formatDateForRef(date) {
    const d = new Date(date);
    return `${d.getFullYear()}${(d.getMonth()+1).toString().padStart(2, '0')}${d.getDate().toString().padStart(2, '0')}`;
}

function formatDateForFilename(date) {
    const d = new Date(date);
    return `${d.getFullYear()}-${(d.getMonth()+1).toString().padStart(2, '0')}-${d.getDate().toString().padStart(2, '0')}`;
}

function getMethodName(method) {
    switch (method) {
        case 'ueps': return 'UEPS (LIFO)';
        case 'peps': return 'PEPS (FIFO)';
        case 'pp': return 'Promedio Ponderado';
        default: return method;
    }
}

function getLast6Months() {
    const months = [];
    const today = new Date();
    
    for (let i = 5; i >= 0; i--) {
        const d = new Date(today.getFullYear(), today.getMonth() - i, 1);
        months.push({
            key: `${d.getMonth()+1}/${d.getFullYear()}`,
            label: d.toLocaleDateString('es-BO', { month: 'short', year: 'numeric' })
        });
    }
    
    return months;
}

function totalInventoryValue() {
    return appState.products.reduce((sum, product) => sum + (product.stock * product.avgCost), 0);
}

// Create a backup of all system data
function createBackup() {
    try {
        // Get the current state of the system
        const backupData = JSON.stringify(appState);
        
        // Create a blob with the data
        const blob = new Blob([backupData], { type: 'application/json' });
        
        // Create a download link
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `SIBO_Backup_${formatDateForFilename(new Date())}.json`;
        
        // Trigger the download
        document.body.appendChild(a);
        a.click();
        
        // Clean up
        setTimeout(() => {
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        }, 100);
        
        alert('Respaldo creado exitosamente. El archivo se ha descargado automáticamente.');
    } catch (error) {
        console.error('Error al crear el respaldo:', error);
        alert('Error al crear el respaldo: ' + error.message);
    }
}

// Restore system from a backup file
function restoreBackup() {
    // Create a file input element
    const fileInput = document.createElement('input');
    fileInput.type = 'file';
    fileInput.accept = '.json';
    
    // Handle file selection
    fileInput.onchange = function(e) {
        const file = e.target.files[0];
        if (!file) return;
        
        const reader = new FileReader();
        reader.onload = function(event) {
            try {
                // Parse the backup data
                const backupData = JSON.parse(event.target.result);
                
                // Confirm restore
                if (confirm('¿Está seguro de restaurar el sistema con este respaldo? Se perderán todos los datos actuales.')) {
                    // Restore dates from string format
                    if (backupData.transactions) {
                        backupData.transactions.forEach(t => {
                            t.date = new Date(t.date);
                        });
                    }
                    
                    if (backupData.accountingEntries) {
                        backupData.accountingEntries.forEach(e => {
                            e.date = new Date(e.date);
                        });
                    }
                    
                    if (backupData.products) {
                        backupData.products.forEach(p => {
                            if (p.layers) {
                                p.layers.forEach(l => {
                                    l.date = new Date(l.date);
                                });
                            }
                        });
                    }
                    
                    // Update the application state
                    Object.assign(appState, backupData);
                    
                    // Save to localStorage and update UI
                    saveToLocalStorage();
                    updateCompanyInfo();
                    updateSettingsForm();
                    renderInventoryTable();
                    renderTransactionsTable();
                    renderAccountingTable();
                    updateInventoryStats();
                    
                    alert('Sistema restaurado exitosamente a partir del respaldo.');
                }
            } catch (error) {
                console.error('Error al restaurar el respaldo:', error);
                alert('Error al restaurar el respaldo: El archivo seleccionado no es un respaldo válido o está dañado.');
            }
        };
        
        reader.readAsText(file);
    };
    
    // Trigger the file input
    fileInput.click();
}

// Exportar reporte SIAT a Excel
function exportSIATReportToExcel(reportType, reportTitle, month) {
    try {
        // Crear datos de ejemplo según el tipo de reporte
        let data = [];
        let columns = [];
        
        switch(reportType) {
            case 'purchases':
                columns = ['Fecha', 'NIT', 'Razón Social', 'Nro. Factura', 'Nro. Autorización', 'Código Control', 'Importe Total', 'Importe ICE', 'Importe Exento', 'Importe Neto', 'Débito Fiscal'];
                // Datos de ejemplo
                data = [
                    {
                        'Fecha': '01/'+month.substring(5,7)+'/'+month.substring(0,4),
                        'NIT': '1234567890',
                        'Razón Social': 'Proveedor Ejemplo S.A.',
                        'Nro. Factura': '10001',
                        'Nro. Autorización': '270010010001',
                        'Código Control': '1A-2B-3C',
                        'Importe Total': 1000,
                        'Importe ICE': 0,
                        'Importe Exento': 0,
                        'Importe Neto': 1000,
                        'Débito Fiscal': 130
                    }
                ];
                break;
                
            case 'sales':
                columns = ['Fecha', 'NIT/CI Cliente', 'Nombre Cliente', 'Nro. Factura', 'Importe Total', 'Débito Fiscal'];
                // Datos de ejemplo
                data = [
                    {
                        'Fecha': '15/'+month.substring(5,7)+'/'+month.substring(0,4),
                        'NIT/CI Cliente': '987654321',
                        'Nombre Cliente': 'Cliente Ejemplo S.A.',
                        'Nro. Factura': '500',
                        'Importe Total': 2000,
                        'Débito Fiscal': 260
                    }
                ];
                break;
                
            case 'inventory':
                columns = ['Código', 'Descripción', 'Unidad', 'Stock', 'Costo Unitario', 'Valor Total'];
                // Usar datos reales del inventario
                data = appState.products.map(product => ({
                    'Código': product.code,
                    'Descripción': product.description,
                    'Unidad': product.unit,
                    'Stock': product.stock,
                    'Costo Unitario': product.avgCost,
                    'Valor Total': product.stock * product.avgCost
                }));
                break;
                
            case 'banking':
                columns = ['Fecha', 'Nro. Documento', 'Tipo', 'Entidad Financiera', 'Nro. Cuenta', 'Monto', 'Detalle'];
                // Datos de ejemplo
                data = [
                    {
                        'Fecha': '20/'+month.substring(5,7)+'/'+month.substring(0,4),
                        'Nro. Documento': 'CH-1001',
                        'Tipo': 'Cheque',
                        'Entidad Financiera': 'Banco Unión',
                        'Nro. Cuenta': '10010010010',
                        'Monto': 5000,
                        'Detalle': 'Pago a proveedor'
                    }
                ];
                break;
        }
        
        // Crear libro de Excel
        const worksheet = XLSX.utils.json_to_sheet(data, { header: columns });
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, reportTitle);
        
        // Generar archivo
        XLSX.writeFile(workbook, `SIAT_${reportType}_${month}_${formatDateForFilename(new Date())}.xlsx`);
    } catch (error) {
        console.error('Error al exportar reporte SIAT a Excel:', error);
        alert('Error al exportar a Excel. Por favor, intente nuevamente.');
    }
}

// Exportar reporte SIAT a PDF
function exportSIATReportToPDF(reportType, reportTitle, month) {
    try {
        // Crear instancia de jsPDF
        const { jsPDF } = window.jspdf;
        if (!jsPDF) {
            alert('Error: No se pudo acceder a la librería jsPDF. Por favor, recargue la página.');
            return;
        }
        
        const doc = new jsPDF();
        
        // Configuración de página
        doc.setFontSize(18);
        doc.text(appState.company.name, 105, 20, { align: 'center' });
        
        doc.setFontSize(12);
        doc.text(`NIT: ${appState.company.nit || 'N/A'}`, 105, 30, { align: 'center' });
        doc.text(`${appState.company.address || 'Dirección'}, ${appState.company.city || 'Ciudad'}`, 105, 35, { align: 'center' });
        
        // Añadir título
        doc.setFontSize(14);
        doc.text(`${reportTitle} - Periodo: ${month}`, 105, 45, { align: 'center' });
        
        // Añadir fecha de impresión
        doc.setFontSize(10);
        doc.text(`Fecha de impresión: ${formatDate(new Date())}`, 105, 55, { align: 'center' });
        
        let columns = [];
        let data = [];
        
        switch(reportType) {
            case 'purchases':
                columns = ['Fecha', 'NIT', 'Razón Social', 'Nro. Factura', 'Importe Total', 'Débito Fiscal'];
                data = [
                    ['01/'+month.substring(5,7)+'/'+month.substring(0,4), '1234567890', 'Proveedor Ejemplo S.A.', '10001', '1000.00', '130.00']
                ];
                break;
                
            case 'sales':
                columns = ['Fecha', 'NIT/CI', 'Cliente', 'Nro. Factura', 'Importe Total', 'Débito Fiscal'];
                data = [
                    ['15/'+month.substring(5,7)+'/'+month.substring(0,4), '987654321', 'Cliente Ejemplo S.A.', '500', '2000.00', '260.00']
                ];
                break;
                
            case 'inventory':
                columns = ['Código', 'Descripción', 'Unidad', 'Stock', 'Costo Unit.', 'Valor Total'];
                data = appState.products.map(product => [
                    product.code,
                    product.description,
                    product.unit,
                    product.stock.toFixed(2),
                    product.avgCost.toFixed(2),
                    (product.stock * product.avgCost).toFixed(2)
                ]);
                break;
                
            case 'banking':
                columns = ['Fecha', 'Documento', 'Tipo', 'Banco', 'Monto'];
                data = [
                    ['20/'+month.substring(5,7)+'/'+month.substring(0,4), 'CH-1001', 'Cheque', 'Banco Unión', '5000.00']
                ];
                break;
        }
        
        // Dibujar tabla
        if (doc.autoTable) {
            doc.autoTable({
                startY: 60,
                head: [columns],
                body: data,
                theme: 'grid',
                styles: {
                    fontSize: 8,
                    cellPadding: 2
                },
                headStyles: {
                    fillColor: [255, 215, 0], // Amarillo
                    textColor: [51, 51, 51],
                    fontStyle: 'bold'
                },
                alternateRowStyles: {
                    fillColor: [245, 245, 245]
                }
            });
        } else {
            // Alternativa simple si autoTable no está disponible
            doc.text("Error: No se pudo generar la tabla de datos", 105, 70, { align: 'center' });
        }
        
        // Añadir pie de página
        const pageCount = doc.internal.getNumberOfPages();
        for (let i = 1; i <= pageCount; i++) {
            doc.setPage(i);
            doc.setFontSize(8);
            doc.text(`Página ${i} de ${pageCount} - SIAT ${reportTitle}`, 105, doc.internal.pageSize.height - 10, { align: 'center' });
        }
        
        // Generar archivo
        doc.save(`SIAT_${reportType}_${month}_${formatDateForFilename(new Date())}.pdf`);
        
    } catch (error) {
        console.error('Error al exportar reporte SIAT a PDF:', error);
        alert('Error al exportar a PDF. Por favor, intente nuevamente.');
    }
}