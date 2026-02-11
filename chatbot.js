// Chat bot for SIBO - Sistema de Inventarios Bolivia
class SIBOChatBot {
    constructor() {
        this.conversationHistory = [];
        this.isOpen = false;
        
        // Common questions and answers
        this.knowledgeBase = {
            "valoracion": {
                question: "¿Cómo funcionan los métodos de valoración de inventario?",
                answer: "SIBO ofrece tres métodos de valoración:<br><br>" +
                        "<strong>1. UEPS (LIFO):</strong> Último en Entrar, Primero en Salir. Las salidas se valoran con los últimos costos registrados.<br><br>" +
                        "<strong>2. PEPS (FIFO):</strong> Primero en Entrar, Primero en Salir. Las salidas se valoran con los costos más antiguos.<br><br>" +
                        "<strong>3. Promedio Ponderado:</strong> Las salidas se valoran al costo promedio ponderado de todas las unidades disponibles."
            },
            "asientos": {
                question: "¿Cómo se generan los asientos contables?",
                answer: "El sistema genera automáticamente asientos contables basados en las transacciones de inventario:<br><br>" +
                        "- Para entradas: Debita la cuenta de Inventario y acredita la cuenta de Compras.<br>" +
                        "- Para salidas: Debita la cuenta de Costo de Ventas y acredita la cuenta de Inventario.<br><br>" +
                        "Las cuentas contables se pueden configurar en la sección de Configuración."
            },
            "siat": {
                question: "¿Qué son los reportes SIAT?",
                answer: "Los reportes SIAT son documentos requeridos por el Servicio de Impuestos Nacionales de Bolivia:<br><br>" +
                        "- <strong>Libro de Compras IVA:</strong> Registra las facturas de proveedores.<br>" +
                        "- <strong>Libro de Ventas IVA:</strong> Registra las facturas emitidas a clientes.<br>" +
                        "- <strong>Inventario Valorado:</strong> Detalla el valor de las existencias.<br>" +
                        "- <strong>Bancarización:</strong> Documenta transacciones que requieren respaldo financiero."
            },
            "backup": {
                question: "¿Cómo realizar copias de seguridad?",
                answer: "Para gestionar tus datos:<br><br>" +
                        "1. Ve a <strong>Configuración > Respaldo y Recuperación</strong><br>" +
                        "2. Haz clic en <strong>Crear Respaldo</strong> para descargar un archivo JSON con todos tus datos.<br>" +
                        "3. Para restaurar, haz clic en <strong>Restaurar Respaldo</strong> y selecciona un archivo de respaldo.<br><br>" +
                        "Recomendamos crear respaldos regularmente para evitar pérdida de información."
            },
            "import": {
                question: "¿Cómo importar datos desde Excel?",
                answer: "Para importar datos:<br><br>" +
                        "1. Descarga la plantilla correspondiente (Inventario, Transacciones o Asientos).<br>" +
                        "2. Completa la plantilla siguiendo el formato indicado.<br>" +
                        "3. En la sección correspondiente, haz clic en <strong>Importar</strong>.<br>" +
                        "4. Selecciona tu archivo Excel y confirma la importación.<br><br>" +
                        "El sistema validará los datos y te mostrará un resumen de la importación."
            },
            "manuales": {
                question: "¿Dónde puedo encontrar los manuales de usuario?",
                answer: "Los manuales de usuario están disponibles en la sección de <strong>Configuración > Documentación</strong>.<br><br>" +
                        "Puedes:<br>" +
                        "- Ver el manual en formato PDF directamente en el navegador<br>" +
                        "- Descargar el manual en formato PDF para consulta offline<br>" +
                        "- Descargar el manual en formato Word si necesitas editarlo<br><br>" +
                        "Los manuales contienen instrucciones detalladas sobre todas las funciones del sistema."
            },
            "errores": {
                question: "¿Qué hacer si encuentro errores en el sistema?",
                answer: "Si encuentras algún error en el sistema:<br><br>" +
                        "1. Verifica tu conexión a internet<br>" +
                        "2. Recarga la página (F5)<br>" +
                        "3. Limpia la caché del navegador<br>" +
                        "4. Si persiste el problema, realiza un respaldo de tus datos<br>" +
                        "5. Si es un error de exportación o importación, asegúrate de tener los permisos necesarios en tu equipo<br><br>" +
                        "Para soporte técnico, contacta a nuestro equipo en soporte@sibo.bo"
            },
            "comenzar": {
                question: "¿Cómo empiezo a usar el sistema?",
                answer: "Para empezar a usar SIBO:<br><br>" +
                        "1. <strong>Configura tu empresa</strong>: Ve a la sección 'Mi Empresa' y completa los datos<br>" +
                        "2. <strong>Configura tus cuentas contables</strong>: En 'Configuración' define las cuentas a utilizar<br>" +
                        "3. <strong>Registra tu inventario inicial</strong>: En 'Inventario', agrega tus productos<br>" +
                        "4. <strong>Comienza a registrar transacciones</strong>: Usa las opciones de 'Entrada' y 'Salida'<br><br>" +
                        "Recomendamos revisar el manual de usuario para aprovechar todas las funciones."
            },
            "obligaciones": {
                question: "¿Qué obligaciones fiscales cubre el sistema?",
                answer: "SIBO te ayuda a cumplir con estas obligaciones fiscales en Bolivia:<br><br>" +
                        "1. <strong>Libro de Compras y Ventas IVA</strong>: Generación de reportes mensuales para el SIN<br>" +
                        "2. <strong>Inventario Valorado</strong>: Documentación requerida para fiscalizaciones<br>" +
                        "3. <strong>Bancarización</strong>: Control de operaciones que requieren respaldo financiero<br>" +
                        "4. <strong>Kardex</strong>: Movimientos de entrada y salida de inventario<br><br>" +
                        "El sistema utiliza los métodos de valoración aceptados por la normativa boliviana."
            },
            "requisitos": {
                question: "¿Cuáles son los requisitos técnicos?",
                answer: "SIBO funciona en cualquier navegador moderno con estas especificaciones mínimas:<br><br>" +
                        "- <strong>Navegadores compatibles</strong>: Chrome, Firefox, Edge, Safari (versiones actualizadas)<br>" +
                        "- <strong>Dispositivos</strong>: Computadoras, laptops, tablets con resolución mínima de 1024x768<br>" +
                        "- <strong>Conexión a internet</strong>: Recomendable para las actualizaciones<br>" +
                        "- <strong>Almacenamiento</strong>: Los datos se guardan localmente, requiere espacio disponible<br><br>" +
                        "El sistema también permite trabajar offline y sincronizar posteriormente."
            },
            "seguridad": {
                question: "¿Cómo protege el sistema mis datos?",
                answer: "SIBO incluye estas medidas de seguridad:<br><br>" +
                        "1. <strong>Almacenamiento local</strong>: Tus datos principales se guardan en tu dispositivo<br>" +
                        "2. <strong>Sistema de respaldos</strong>: Facilita la creación de copias de seguridad regulares<br>" +
                        "3. <strong>Recuperación de datos</strong>: Restauración desde archivos de respaldo<br>" +
                        "4. <strong>Control de acceso</strong>: Sistema de usuarios y contraseñas<br><br>" +
                        "Recomendamos realizar respaldos periódicos y guardarlos en ubicaciones seguras."
            }
        };
        
        // Welcome messages
        this.welcomeMessages = [
            "¡Hola! Soy el asistente virtual de SIBO. ¿En qué puedo ayudarte?",
            "Bienvenido a SIBO. Estoy aquí para resolver tus dudas sobre el sistema.",
            "¿Tienes preguntas sobre cómo utilizar SIBO? Estoy aquí para ayudarte."
        ];
        
        // Suggestions for new users
        this.newUserSuggestions = [
            "¿Cómo empiezo a usar el sistema?",
            "¿Qué método de valoración debo elegir?",
            "¿Cómo agregar mi primer producto?",
            "¿Dónde puedo encontrar los manuales?",
            "¿Cómo realizar un respaldo?"
        ];
        
        // Create chat bot interface
        this.createChatInterface();
    }
    
    createChatInterface() {
        // Create container
        const chatContainer = document.createElement('div');
        chatContainer.id = 'chat-container';
        chatContainer.className = 'chat-container';
        
        // Create chat button
        const chatButton = document.createElement('button');
        chatButton.id = 'chat-button';
        chatButton.className = 'chat-button';
        chatButton.innerHTML = '<i class="bi bi-chat-dots-fill"></i>';
        chatButton.title = 'Asistente SIBO';
        
        // Create chat panel
        const chatPanel = document.createElement('div');
        chatPanel.id = 'chat-panel';
        chatPanel.className = 'chat-panel';
        
        // Create chat header
        const chatHeader = document.createElement('div');
        chatHeader.className = 'chat-header';
        chatHeader.innerHTML = `
            <div class="chat-title">
                <i class="bi bi-robot"></i>
                <span>Asistente SIBO</span>
            </div>
            <button id="close-chat" class="close-chat">
                <i class="bi bi-x-lg"></i>
            </button>
        `;
        
        // Create chat messages container
        const chatMessages = document.createElement('div');
        chatMessages.id = 'chat-messages';
        chatMessages.className = 'chat-messages';
        
        // Create suggestions container
        const suggestionsContainer = document.createElement('div');
        suggestionsContainer.id = 'chat-suggestions';
        suggestionsContainer.className = 'chat-suggestions';
        
        // Create chat input area
        const chatInputArea = document.createElement('div');
        chatInputArea.className = 'chat-input-area';
        chatInputArea.innerHTML = `
            <input type="text" id="chat-input" placeholder="Escribe tu pregunta aquí...">
            <button id="send-message">
                <i class="bi bi-send-fill"></i>
            </button>
        `;
        
        // Assemble chat panel
        chatPanel.appendChild(chatHeader);
        chatPanel.appendChild(chatMessages);
        chatPanel.appendChild(suggestionsContainer);
        chatPanel.appendChild(chatInputArea);
        
        // Assemble chat container
        chatContainer.appendChild(chatButton);
        chatContainer.appendChild(chatPanel);
        
        // Add to document
        document.body.appendChild(chatContainer);
        
        // Add event listeners
        chatButton.addEventListener('click', () => this.toggleChat());
        document.getElementById('close-chat').addEventListener('click', () => this.toggleChat());
        document.getElementById('send-message').addEventListener('click', () => this.sendMessage());
        document.getElementById('chat-input').addEventListener('keypress', (e) => {
            if (e.key === 'Enter') this.sendMessage();
        });
    }
    
    toggleChat() {
        const chatPanel = document.getElementById('chat-panel');
        const chatButton = document.getElementById('chat-button');
        
        this.isOpen = !this.isOpen;
        
        if (this.isOpen) {
            chatPanel.classList.add('open');
            chatButton.classList.add('hidden');
            
            // If first time opening, show welcome message
            if (this.conversationHistory.length === 0) {
                this.showWelcomeMessage();
            }
        } else {
            chatPanel.classList.remove('open');
            chatButton.classList.remove('hidden');
        }
    }
    
    showWelcomeMessage() {
        // Pick a random welcome message
        const welcomeMsg = this.welcomeMessages[Math.floor(Math.random() * this.welcomeMessages.length)];
        this.addBotMessage(welcomeMsg);
        
        // Add suggestions for new users
        this.showSuggestions(this.newUserSuggestions);
        
        // Add FAQ topics
        setTimeout(() => {
            this.addBotMessage("Estas son algunas preguntas frecuentes sobre SIBO:");
            const faqTopics = Object.keys(this.knowledgeBase).map(key => 
                this.knowledgeBase[key].question
            );
            this.showSuggestions(faqTopics);
        }, 500);
    }
    
    showSuggestions(suggestions) {
        const suggestionsContainer = document.getElementById('chat-suggestions');
        if (!suggestionsContainer) return;
        
        suggestionsContainer.innerHTML = '';
        
        suggestions.forEach(suggestion => {
            const pill = document.createElement('button');
            pill.className = 'suggestion-pill';
            pill.textContent = suggestion;
            pill.addEventListener('click', () => {
                const chatInput = document.getElementById('chat-input');
                if (chatInput) {
                    chatInput.value = suggestion;
                    this.sendMessage();
                }
            });
            suggestionsContainer.appendChild(pill);
        });
    }
    
    sendMessage() {
        const inputElement = document.getElementById('chat-input');
        if (!inputElement) return;
        
        const message = inputElement.value.trim();
        
        if (message === '') return;
        
        // Add user message to chat
        this.addUserMessage(message);
        
        // Clear input
        inputElement.value = '';
        
        // Process message and respond
        this.processMessage(message);
    }
    
    processMessage(message) {
        // Add to conversation history
        this.conversationHistory.push({
            role: 'user',
            content: message
        });
        
        // Check if the message is about the manual
        const manualKeywords = ['manual', 'guía', 'guia', 'documento', 'documentación', 'documentacion', 'pdf', 'word', 'descargar'];
        const isAskingForManual = manualKeywords.some(keyword => message.toLowerCase().includes(keyword));
        
        if (isAskingForManual) {
            this.provideManualInfo();
            return;
        }
        
        // Find a match in knowledge base
        let responded = false;
        
        // First check for exact matches with KB questions
        for (const key in this.knowledgeBase) {
            if (this.knowledgeBase[key].question.toLowerCase() === message.toLowerCase()) {
                this.addBotMessage(this.knowledgeBase[key].answer);
                responded = true;
                break;
            }
        }
        
        // If no exact match, check for keywords
        if (!responded) {
            const keywords = {
                'valor': 'valoracion',
                'valoración': 'valoracion',
                'valoracion': 'valoracion',
                'ueps': 'valoracion',
                'peps': 'valoracion',
                'lifo': 'valoracion',
                'fifo': 'valoracion',
                'promedio': 'valoracion',
                
                'asiento': 'asientos',
                'contable': 'asientos',
                'contabilidad': 'asientos',
                'cuenta': 'asientos',
                
                'siat': 'siat',
                'impuesto': 'siat',
                'iva': 'siat',
                'libro': 'siat',
                'compra': 'siat',
                'venta': 'siat',
                
                'backup': 'backup',
                'respaldo': 'backup',
                'copia': 'backup',
                'seguridad': 'backup',
                'restaurar': 'backup',
                
                'import': 'import',
                'importar': 'import',
                'excel': 'import',
                'plantilla': 'import',
                
                'manual': 'manuales',
                'documentación': 'manuales',
                'documentacion': 'manuales',
                'guía': 'manuales',
                'guia': 'manuales',
                'pdf': 'manuales',
                'word': 'manuales',
                
                'error': 'errores',
                'falla': 'errores',
                'problema': 'errores',
                'ayuda': 'errores',
                'soporte': 'errores',
                
                'empezar': 'comenzar',
                'iniciar': 'comenzar',
                'comenzar': 'comenzar',
                'primeros pasos': 'comenzar',
                'configurar': 'comenzar',
                
                'obligación': 'obligaciones',
                'obligacion': 'obligaciones',
                'fiscal': 'obligaciones',
                'impuestos': 'obligaciones',
                'sin': 'obligaciones',
                
                'requisito': 'requisitos',
                'técnico': 'requisitos',
                'tecnico': 'requisitos',
                'navegador': 'requisitos',
                'dispositivo': 'requisitos',
                
                'seguro': 'seguridad',
                'protección': 'seguridad',
                'proteccion': 'seguridad',
                'datos': 'seguridad',
                'privacidad': 'seguridad'
            };
            
            // Check message for keywords
            const messageLower = message.toLowerCase();
            for (const keyword in keywords) {
                if (messageLower.includes(keyword)) {
                    const topicKey = keywords[keyword];
                    this.addBotMessage(this.knowledgeBase[topicKey].answer);
                    responded = true;
                    break;
                }
            }
        }
        
        // If still no response, give a fallback
        if (!responded) {
            this.addBotMessage("Lo siento, no tengo información específica sobre eso. Aquí hay algunos temas sobre los que puedo ayudarte:");
            const faqTopics = Object.keys(this.knowledgeBase).map(key => 
                this.knowledgeBase[key].question
            );
            this.showSuggestions(faqTopics);
        } else {
            // After responding, show related questions
            setTimeout(() => {
                this.addBotMessage("¿Hay algo más en lo que pueda ayudarte?");
                const otherQuestions = Object.keys(this.knowledgeBase)
                    .map(key => this.knowledgeBase[key].question)
                    .filter(q => q.toLowerCase() !== message.toLowerCase())
                    .sort(() => 0.5 - Math.random()) // Shuffle array
                    .slice(0, 3);
                    
                this.showSuggestions(otherQuestions);
            }, 1000);
        }
        
        // Add to conversation history
        this.conversationHistory.push({
            role: 'assistant',
            content: 'Responded with knowledge base or manual info'
        });
    }
    
    addUserMessage(message) {
        const chatMessages = document.getElementById('chat-messages');
        if (!chatMessages) return;
        
        const messageElement = document.createElement('div');
        messageElement.className = 'chat-message user-message';
        messageElement.textContent = message;
        chatMessages.appendChild(messageElement);
        
        // Scroll to bottom
        chatMessages.scrollTop = chatMessages.scrollHeight;
    }
    
    addBotMessage(message) {
        const chatMessages = document.getElementById('chat-messages');
        if (!chatMessages) return;
        
        const messageElement = document.createElement('div');
        messageElement.className = 'chat-message bot-message';
        messageElement.innerHTML = message;
        chatMessages.appendChild(messageElement);
        
        // Scroll to bottom
        chatMessages.scrollTop = chatMessages.scrollHeight;
    }
    
    provideManualInfo() {
        this.addBotMessage("Los manuales de usuario están disponibles en la sección <strong>Configuración > Documentación</strong>.");
        
        // Crear enlaces de descarga directa desde el chat
        const chatMessages = document.getElementById('chat-messages');
        if (chatMessages) {
            const manualLinks = document.createElement('div');
            manualLinks.className = 'chat-message bot-message';
            manualLinks.innerHTML = `
                <p>También puedes descargarlos directamente desde aquí:</p>
                <div style="display: flex; flex-wrap: wrap; gap: 10px; margin-top: 10px;">
                    <a href="Manual.pdf" target="_blank" style="display: inline-flex; align-items: center; background: #f5f5f5; padding: 8px 12px; border-radius: 5px; text-decoration: none; color: #333; font-size: 13px;">
                        <i class="bi bi-file-pdf" style="margin-right: 5px;"></i> Ver PDF (Tamaño Carta)
                    </a>
                    <a href="Manual.pdf" download="SIBO_Manual_Usuario.pdf" style="display: inline-flex; align-items: center; background: #f5f5f5; padding: 8px 12px; border-radius: 5px; text-decoration: none; color: #333; font-size: 13px;">
                        <i class="bi bi-download" style="margin-right: 5px;"></i> Descargar PDF
                    </a>
                    <a href="Manual.docx" download="SIBO_Manual_Usuario.docx" style="display: inline-flex; align-items: center; background: #f5f5f5; padding: 8px 12px; border-radius: 5px; text-decoration: none; color: #333; font-size: 13px;">
                        <i class="bi bi-file-word" style="margin-right: 5px;"></i> Descargar Word
                    </a>
                </div>
            `;
            chatMessages.appendChild(manualLinks);
            chatMessages.scrollTop = chatMessages.scrollHeight;
        }
        
        setTimeout(() => {
            this.showSuggestions([
                "¿Cómo usar los métodos de valoración?",
                "¿Cómo generar asientos contables?",
                "¿Cómo realizar un respaldo?"
            ]);
        }, 1000);
    }
}

// Initialize the chat bot when the DOM is loaded
document.addEventListener('DOMContentLoaded', () => {
    try {
        window.siboChat = new SIBOChatBot();
        console.log('Chatbot initialized successfully');
    } catch (error) {
        console.error('Error initializing chatbot:', error);
        // Try to initialize again after a small delay if it failed
        setTimeout(() => {
            try {
                if (!window.siboChat) {
                    window.siboChat = new SIBOChatBot();
                    console.log('Chatbot initialized on second attempt');
                }
            } catch (e) {
                console.error('Failed to initialize chatbot on second attempt:', e);
            }
        }, 2000);
    }
});