document.addEventListener('DOMContentLoaded', () => {
    // Referencias a los elementos del DOM
    const fileUpload = document.getElementById('file-upload');
    const micButton = document.getElementById('mic-button');
    const resetButton = document.getElementById('reset-button');
    const exportButton = document.getElementById('export-button');
    const inventoryList = document.getElementById('inventory-list');
    const status = document.getElementById('status');

    let inventoryData = [];
    let fuse;
    let originalWorkbook; // Guardamos el libro original para mantener estilos

    // --- LÓGICA DE CARGA DE EXCEL ---
    fileUpload.addEventListener('change', (event) => {
        const file = event.target.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (e) => {
            const data = new Uint8Array(e.target.result);
            originalWorkbook = XLSX.read(data, { type: 'array', cellStyles: true });
            const worksheet = originalWorkbook.Sheets[originalWorkbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(worksheet);
            
            // Mapeamos los datos y nos aseguramos que 'Stock' sea un número
            inventoryData = jsonData.map(item => ({
                ...item,
                'Stock': 0 // Inicializamos el stock a 0
            }));

            // Inicializamos Fuse.js para la búsqueda por voz
            fuse = new Fuse(inventoryData, {
                keys: ['Producto'],
                includeScore: true,
                threshold: 0.4 // Ajusta este valor para ser más o menos estricto
            });

            status.textContent = `${inventoryData.length} productos cargados. Listo para inventariar.`;
            micButton.disabled = false;
            resetButton.disabled = false;
            exportButton.disabled = false;
            renderInventory();
        };
        reader.readAsArrayBuffer(file);
    });

    // --- RENDERIZADO DE LA LISTA ---
    function renderInventory() {
        inventoryList.innerHTML = '';
        inventoryData.forEach(item => {
            const listItem = document.createElement('div');
            listItem.className = 'inventory-item';
            listItem.innerHTML = `
                <span>${item['Producto']} (${item['UMB']})</span>
                <span>${item['Stock']}</span>
            `;
            inventoryList.appendChild(listItem);
        });
    }

    // --- LÓGICA DE RECONOCIMIENTO DE VOZ ---
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
        micButton.disabled = true;
        status.textContent = "El reconocimiento de voz no es compatible en este navegador.";
        return;
    }
    const recognition = new SpeechRecognition();
    recognition.lang = 'es-ES';
    recognition.interimResults = false;

    micButton.addEventListener('click', () => {
        if (micButton.classList.contains('is-listening')) {
            recognition.stop();
        } else {
            recognition.start();
        }
    });

    recognition.onstart = () => {
        micButton.classList.add('is-listening');
        status.textContent = 'Escuchando...';
    };

    recognition.onend = () => {
        micButton.classList.remove('is-listening');
        status.textContent = 'Micrófono desactivado. Vuelve a pulsar para hablar.';
    };
    
    recognition.onerror = (event) => {
        status.textContent = `Error de micrófono: ${event.error}`;
        micButton.classList.remove('is-listening');
    };

    recognition.onresult = (event) => {
        const transcript = event.results[0][0].transcript.trim();
        processVoiceCommand(transcript);
    };

    function processVoiceCommand(command) {
        // Buscamos un número al final del comando
        const match = command.match(/(.+?)\s+(\d+)$/);
        if (!match) {
            status.textContent = `No se entendió: "${command}". Prueba "Producto [cantidad]".`;
            return;
        }

        const productName = match[1].trim();
        const quantity = parseInt(match[2], 10);

        // Usamos Fuse.js para encontrar el producto más parecido
        const results = fuse.search(productName);
        if (results.length === 0) {
            status.textContent = `Producto no encontrado: "${productName}".`;
            return;
        }

        const foundItem = results[0].item;
        foundItem.Stock += quantity; // Sumamos la cantidad

        status.textContent = `Añadido: ${quantity} a ${foundItem.Producto}. Total: ${foundItem.Stock}`;
        renderInventory();
    }
    
    // --- LÓGICA DE LOS BOTONES DE ACCIÓN ---
    resetButton.addEventListener('click', () => {
        if (confirm('¿Estás seguro de que quieres resetear todas las cantidades a 0?')) {
            inventoryData.forEach(item => item.Stock = 0);
            renderInventory();
            status.textContent = 'Cantidades reseteadas a 0.';
        }
    });

    exportButton.addEventListener('click', () => {
        // Actualizamos la hoja de cálculo en memoria con los nuevos datos de stock
        const worksheet = originalWorkbook.Sheets[originalWorkbook.SheetNames[0]];
        inventoryData.forEach((item, index) => {
            // Asumimos que la cabecera está en la fila 1, los datos empiezan en la fila 2
            // Buscamos la columna 'Stock' para obtener su índice (0=A, 1=B, 2=C, 3=D)
            const headers = XLSX.utils.sheet_to_json(worksheet, { header: 1 })[0];
            const stockColumnIndex = headers.indexOf('Stock');

            if (stockColumnIndex !== -1) {
                const cellRef = XLSX.utils.encode_cell({ r: index + 1, c: stockColumnIndex });
                XLSX.utils.sheet_add_aoa(worksheet, [[item.Stock]], { origin: cellRef });
            }
        });
        
        // Generamos el nombre del archivo
        const monthNames = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
        const currentMonth = monthNames[new Date().getMonth()];
        const fileName = `Inventario Bares ${currentMonth}.xlsx`;

        // Exportamos el libro modificado, que conserva los estilos
        XLSX.writeFile(originalWorkbook, fileName);
    });
});