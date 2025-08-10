// ImportPedidoExcel.js
// Script para importar líneas de pedido desde un archivo Excel (.xlsx)
// Requiere SheetJS (xlsx.min.js) cargado en la página

function addImportPedidoExcelButton(targetSelector, onLinesParsed) {
    if (typeof XLSX === 'undefined') {
        alert('Error: SheetJS (XLSX) no está cargado.');
        console.error('SheetJS (XLSX) no está cargado.');
        return;
    }
    console.log('addImportPedidoExcelButton inicializado');
    // Crea el botón y el input file
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'btn btn-outline-success btn-sm ml-2';
    btn.innerHTML = '<i class="fas fa-file-excel"></i> Importar Excel';
    btn.onclick = () => fileInput.click();

    const fileInput = document.createElement('input');
    fileInput.type = 'file';
    fileInput.accept = '.xlsx';
    fileInput.style.display = 'none';
    fileInput.addEventListener('change', function (event) {
        console.log('Archivo seleccionado:', event.target.files);

        if (event.target.files.length === 0) return;
        const file = event.target.files[0];
        const reader = new FileReader();
        reader.onload = function (e) {
            console.log('Leyendo archivo Excel...');
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            // Solo la primera hoja ("Export")
            const sheetName = workbook.SheetNames[0];
            if (sheetName !== 'Export') {
                alert('La primera hoja del Excel debe llamarse "Export".');
                return;
            }
            const sheet = workbook.Sheets[sheetName];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
            console.log('Filas leídas:', rows);
            if (rows.length <= 1) {
                alert('El archivo no contiene datos.');
                return;
            }
            // Buscar índices de las columnas por cabecera
            const header = rows[0];
            const idxDescripcion = header.findIndex(h => h && h.toString().toUpperCase().includes('DESCRICION'));
            const idxUds = header.findIndex(h => h && h.toString().toUpperCase().includes('UDS'));
            const idxPrecio = header.findIndex(h => h && h.toString().toUpperCase().includes('PRECIO'));
            console.log('Índices encontrados:', idxDescripcion, idxUds, idxPrecio);
            if (idxDescripcion === -1 || idxUds === -1 || idxPrecio === -1) {
                alert('No se encontraron las columnas necesarias (DESCRICION, Uds, Precio) en el archivo.');
                return;
            }
            // Procesar filas a partir de la segunda (índice 1)
            const newLines = [];
            for (let i = 1; i < rows.length; i++) {
                const row = rows[i];
                const descripcion = row[idxDescripcion] ? String(row[idxDescripcion]).trim() : '';
                const uds = row[idxUds] ? parseFloat(row[idxUds]) : 0;
                const precio = row[idxPrecio] ? parseFloat(row[idxPrecio]) : 0;
                if (descripcion && uds > 0) {
                    newLines.push({ descripcion, uds, precio });
                }
            }
            if (newLines.length === 0) {
                alert('No se encontraron líneas válidas en el archivo.');
                return;
            }
            onLinesParsed(newLines);
        };
        reader.readAsArrayBuffer(file);
    });

    // Insertar el botón en el target
    const container = document.querySelector(targetSelector);
    if (container) {
        container.appendChild(btn);
        container.appendChild(fileInput);
    }
}

// Ejemplo de uso:
// addImportPedidoExcelButton('#import-excel-container', function(lines) {
//     // lines es un array de objetos: { descripcion, uds, precio }
//     // Aquí debes añadir las líneas a la interfaz del pedido
// });
