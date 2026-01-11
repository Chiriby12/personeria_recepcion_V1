const { app, BrowserWindow, ipcMain } = require('electron');
const path = require('path');
const ExcelJS = require('exceljs');
const fs = require('fs');

let mainWindow;

// Ruta del archivo Excel en el escritorio
const excelPath = path.join(app.getPath('desktop'), 'solicitudes.xlsx');

// Ruta del archivo Excel en la carpeta del programa (backup local)
const excelPathLocal = path.join(__dirname, 'solicitudes_local.xlsx');

// URL del Google Apps Script
const GOOGLE_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbyBbmTzkJq_SvB4HoiSZpE2pvs1qjtC9kvxYv6pmCzFxpa5V9a8vTamXv_mmlYVXiE/exec';

// CONTRASEÑA PARA EDITAR
const PASSWORD_EDICION = 'admin123';

function createWindow() {
    mainWindow = new BrowserWindow({
        width: 1400,
        height: 900,
        webPreferences: {
            preload: path.join(__dirname, 'preload.js'),
            contextIsolation: true,
            nodeIntegration: false
        }
    });
    mainWindow.loadFile('index.html');
}

// Función para calcular rango de edad automáticamente
function calcularRangoEdad(edad) {
    const edadNum = parseInt(edad);
    if (edadNum <= 17) return 'MENOR DE 18 AÑOS';
    if (edadNum >= 18 && edadNum <= 29) return '18 A 29 AÑOS';
    if (edadNum >= 30 && edadNum <= 59) return '30 A 59 AÑOS';
    if (edadNum >= 60) return 'ADULTO MAYOR';
    return '';
}

// Función para determinar color según condición especial
function obtenerColorCondicion(condicion) {
    const condicionUpper = condicion.toUpperCase();
    if (condicionUpper === 'EMBARAZO' || condicionUpper === 'NIÑOS EN BRAZOS') {
        return 'FFFFFF00'; // Amarillo
    }
    if (condicionUpper === 'CONDICIÓN DE SALUD') {
        return 'FFFFA500'; // Naranja
    }
    return null; // Sin color
}

// Función para crear estructura de Excel
async function crearEstructuraExcel() {
    const workbook = new ExcelJS.Workbook();
    
    // HOJA 1: Solicitudes (datos principales)
    const worksheet = workbook.addWorksheet('Solicitudes');
    
    worksheet.columns = [
        { header: 'Fecha', key: 'fecha', width: 18 },
        { header: 'Nombre Completo', key: 'nombreCompleto', width: 35 },
        { header: 'No. de Cédula', key: 'numeroDocumento', width: 18 },
        { header: 'Teléfono', key: 'telefono', width: 15 },
        { header: 'Correo Electrónico', key: 'correo', width: 30 },
        { header: 'Dirección de Vivienda', key: 'direccion', width: 40 },
        { header: 'Zona', key: 'zona', width: 12 },
        { header: 'Género', key: 'genero', width: 15 },
        { header: 'Edad', key: 'edad', width: 10 },
        { header: 'Rango de Edad', key: 'rangoEdad', width: 20 },
        { header: 'Régimen de Salud', key: 'regimenSalud', width: 18 },
        { header: 'Tipo de Discapacidad', key: 'tipoDiscapacidad', width: 20 },
        { header: 'VCA', key: 'vca', width: 12 },
        { header: 'Condición Especial', key: 'condicionEspecial', width: 20 },
        { header: 'Tema', key: 'tema', width: 30 },
        { header: 'Funcionario', key: 'funcionario', width: 30 },
        { header: 'Responsable del Filtro', key: 'responsableFiltro', width: 25 },
        { header: 'Ya fue Atendido', key: 'yaAtendido', width: 18 },
        { header: 'Observaciones', key: 'observaciones', width: 50 }
    ];

    // Estilo del encabezado
    worksheet.getRow(1).font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
    worksheet.getRow(1).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF4472C4' }
    };
    worksheet.getRow(1).alignment = { horizontal: 'center', vertical: 'middle' };

    // ACTIVAR AUTOFILTRO
    worksheet.autoFilter = {
        from: 'A1',
        to: 'S1'
    };

    // PROTEGER LA HOJA pero permitir filtros
    await worksheet.protect(PASSWORD_EDICION, {
        autoFilter: true,
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        formatColumns: false,
        formatRows: false,
        insertColumns: false,
        insertRows: false,
        insertHyperlinks: false,
        deleteColumns: false,
        deleteRows: false,
        sort: true,
        pivotTables: false
    });

    // HOJA 2: Búsqueda mejorada
    const busquedaSheet = workbook.addWorksheet('Búsqueda');
    
    // Título
    busquedaSheet.mergeCells('A1:S1');
    busquedaSheet.getCell('A1').value = '🔍 BÚSQUEDA DE SOLICITUDES';
    busquedaSheet.getCell('A1').font = { bold: true, size: 16, color: { argb: 'FFFFFFFF' } };
    busquedaSheet.getCell('A1').fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF2E7D32' }
    };
    busquedaSheet.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
    busquedaSheet.getRow(1).height = 30;

    // Instrucciones mejoradas
    busquedaSheet.mergeCells('A3:S4');
    busquedaSheet.getCell('A3').value = 
        '📋 CÓMO BUSCAR:\n' +
        '1. Haga clic en las flechas ▼ de cualquier columna\n' +
        '2. Use "Filtros de texto" para buscar por nombre, cédula, etc.\n' +
        '3. O use Ctrl+B para buscar texto específico';
    busquedaSheet.getCell('A3').font = { size: 11, bold: true };
    busquedaSheet.getCell('A3').alignment = { 
        horizontal: 'left', 
        vertical: 'top',
        wrapText: true 
    };
    busquedaSheet.getCell('A3').fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFFEF5E7' }
    };
    busquedaSheet.getCell('A3').border = {
        top: { style: 'thin' },
        left: { style: 'thin' },
        bottom: { style: 'thin' },
        right: { style: 'thin' }
    };
    busquedaSheet.getRow(3).height = 60;

    // Encabezados con filtros
    busquedaSheet.getRow(6).values = [
        'Fecha', 
        'Nombre Completo',
        'No. de Cédula', 
        'Teléfono',
        'Correo Electrónico',
        'Dirección de Vivienda',
        'Zona',
        'Género',
        'Edad',
        'Rango de Edad',
        'Régimen de Salud',
        'Tipo de Discapacidad',
        'VCA',
        'Condición Especial',
        'Tema',
        'Funcionario',
        'Responsable del Filtro',
        'Ya fue Atendido',
        'Observaciones'
    ];
    busquedaSheet.getRow(6).font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    busquedaSheet.getRow(6).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF4472C4' }
    };

    // Ajustar anchos
    busquedaSheet.getColumn(1).width = 18;
    busquedaSheet.getColumn(2).width = 35;
    busquedaSheet.getColumn(3).width = 18;
    busquedaSheet.getColumn(4).width = 15;
    busquedaSheet.getColumn(5).width = 30;
    busquedaSheet.getColumn(6).width = 40;
    busquedaSheet.getColumn(7).width = 12;
    busquedaSheet.getColumn(8).width = 15;
    busquedaSheet.getColumn(9).width = 10;
    busquedaSheet.getColumn(10).width = 20;
    busquedaSheet.getColumn(11).width = 18;
    busquedaSheet.getColumn(12).width = 20;
    busquedaSheet.getColumn(13).width = 12;
    busquedaSheet.getColumn(14).width = 20;
    busquedaSheet.getColumn(15).width = 30;
    busquedaSheet.getColumn(16).width = 30;
    busquedaSheet.getColumn(17).width = 25;
    busquedaSheet.getColumn(18).width = 18;
    busquedaSheet.getColumn(19).width = 50;

    // ACTIVAR AUTOFILTRO
    busquedaSheet.autoFilter = {
        from: 'A6',
        to: 'S6'
    };

    // PROTEGER pero permitir filtros
    await busquedaSheet.protect(PASSWORD_EDICION, {
        autoFilter: true,
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        formatColumns: false,
        formatRows: false,
        insertColumns: false,
        insertRows: false,
        insertHyperlinks: false,
        deleteColumns: false,
        deleteRows: false,
        sort: true,
        pivotTables: false
    });

    return workbook;
}

// Inicializar archivos Excel de forma independiente
async function initializeExcel() {
    // Crear archivo en el escritorio si no existe
    if (!fs.existsSync(excelPath)) {
        const workbookDesktop = await crearEstructuraExcel();
        await workbookDesktop.xlsx.writeFile(excelPath);
        console.log('Archivo Excel creado en escritorio:', excelPath);
    }

    // Crear archivo local si no existe
    if (!fs.existsSync(excelPathLocal)) {
        const workbookLocal = await crearEstructuraExcel();
        await workbookLocal.xlsx.writeFile(excelPathLocal);
        console.log('Archivo Excel local creado en:', excelPathLocal);
    }
}

// 🆕 Función para guardar en Google Sheets (NUEVA - TODO EN MAYÚSCULAS)
async function guardarEnGoogleSheets(data) {
    try {
        const payload = {
            fecha: data.fecha,
            nombreCompleto: data.nombreCompleto.toUpperCase(),
            numeroDocumento: data.numeroDocumento.toUpperCase(),
            telefono: data.telefono.toUpperCase(),
            correo: data.correo.toUpperCase(),
            direccion: data.direccion.toUpperCase(),
            zona: data.zona.toUpperCase(),
            genero: data.genero.toUpperCase(),
            edad: data.edad.toString(),
            rangoEdad: data.rangoEdad,
            regimenSalud: data.regimenSalud.toUpperCase(),
            tipoDiscapacidad: data.tipoDiscapacidad.toUpperCase(),
            vca: data.vca.toUpperCase(),
            condicionEspecial: data.condicionEspecial.toUpperCase(),
            tema: data.tema.toUpperCase(),
            funcionario: data.funcionario.toUpperCase(),
            responsableFiltro: data.responsableFiltro.toUpperCase(),
            yaAtendido: data.yaAtendido.toUpperCase(),
            observaciones: (data.observaciones || '').toUpperCase()
        };

        const response = await fetch(GOOGLE_SCRIPT_URL, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(payload),
            redirect: 'follow'
        });

        if (response.ok || response.redirected) {
            return { success: true, message: 'Guardado en Google Sheets' };
        } else {
            return { success: false, message: 'Error al guardar en Google Sheets' };
        }
        
    } catch (error) {
        console.error('Error al guardar en Google Sheets:', error);
        return { success: false, message: 'Sin conexión a Google Sheets' };
    }
}

// 🆕 Función para ACTUALIZAR en Google Sheets (CORREGIDA)
async function actualizarEnGoogleSheets(numeroDocumentoOriginal, data) {
    try {
        const payload = {
            action: 'update', // Identificador para actualizar
            numeroDocumento: numeroDocumentoOriginal.toUpperCase(), // ✅ Usar la cédula ORIGINAL
            fecha: data.fecha,
            nombreCompleto: data.nombreCompleto.toUpperCase(),
            telefono: data.telefono.toUpperCase(),
            correo: data.correo.toUpperCase(),
            direccion: data.direccion.toUpperCase(),
            zona: data.zona.toUpperCase(),
            genero: data.genero.toUpperCase(),
            edad: data.edad.toString(),
            rangoEdad: data.rangoEdad,
            regimenSalud: data.regimenSalud.toUpperCase(),
            tipoDiscapacidad: data.tipoDiscapacidad.toUpperCase(),
            vca: data.vca.toUpperCase(),
            condicionEspecial: data.condicionEspecial.toUpperCase(),
            tema: data.tema.toUpperCase(),
            funcionario: data.funcionario.toUpperCase(),
            responsableFiltro: data.responsableFiltro.toUpperCase(),
            yaAtendido: data.yaAtendido.toUpperCase(),
            observaciones: (data.observaciones || '').toUpperCase()
        };

        console.log('Enviando actualización a Google Sheets:', JSON.stringify(payload)); // ✅ Cambiado a console.log

        const response = await fetch(GOOGLE_SCRIPT_URL, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(payload),
            redirect: 'follow'
        });

        const responseText = await response.text();
        console.log('Respuesta de Google Sheets:', responseText); // ✅ Cambiado a console.log

        if (response.ok || response.redirected) {
            return { success: true, message: 'Actualizado en Google Sheets' };
        } else {
            return { success: false, message: 'Error al actualizar en Google Sheets' };
        }
        
    } catch (error) {
        console.error('Error al actualizar en Google Sheets:', error);
        return { success: false, message: 'Sin conexión a Google Sheets' };
    }
}

// Función para guardar en un archivo específico
async function guardarEnExcel(filePath, data) {
    const workbook = new ExcelJS.Workbook();
    
    // Intentar abrir el archivo con reintentos
    let attempts = 0;
    const maxAttempts = 3;
    let loaded = false;

    while (attempts < maxAttempts && !loaded) {
        try {
            await workbook.xlsx.readFile(filePath);
            loaded = true;
        } catch (error) {
            attempts++;
            if (attempts < maxAttempts) {
                await new Promise(resolve => setTimeout(resolve, 500));
            } else {
                throw new Error(`No se pudo acceder al archivo: ${filePath}`);
            }
        }
    }

    const solicitudesSheet = workbook.getWorksheet('Solicitudes');
    const busquedaSheet = workbook.getWorksheet('Búsqueda');

    // DESPROTEGER TEMPORALMENTE PARA EDITAR
    await solicitudesSheet.unprotect(PASSWORD_EDICION);
    await busquedaSheet.unprotect(PASSWORD_EDICION);

    // Calcular rango de edad automáticamente
    const rangoEdad = calcularRangoEdad(data.edad);

    // Crear el nuevo registro con TODOS LOS DATOS EN MAYÚSCULAS
    const newRow = {
        fecha: new Date().toLocaleString('es-CO', {
            timeZone: 'America/Bogota',
            year: 'numeric',
            month: '2-digit',
            day: '2-digit'
        }),
        nombreCompleto: data.nombreCompleto.toUpperCase(),
        numeroDocumento: data.numeroDocumento.toUpperCase(),
        telefono: data.telefono.toUpperCase(),
        correo: data.correo.toUpperCase(),
        direccion: data.direccion.toUpperCase(),
        zona: data.zona.toUpperCase(),
        genero: data.genero.toUpperCase(),
        edad: data.edad.toString(),
        rangoEdad: rangoEdad,
        regimenSalud: data.regimenSalud.toUpperCase(),
        tipoDiscapacidad: data.tipoDiscapacidad.toUpperCase(),
        vca: data.vca.toUpperCase(),
        condicionEspecial: data.condicionEspecial.toUpperCase(),
        tema: data.tema.toUpperCase(),
        funcionario: data.funcionario.toUpperCase(),
        responsableFiltro: data.responsableFiltro.toUpperCase(),
        yaAtendido: data.yaAtendido.toUpperCase(),
        observaciones: (data.observaciones || '').toUpperCase()
    };

    // Determinar color según condición especial
    const colorFondo = obtenerColorCondicion(data.condicionEspecial);

    // Agregar a la hoja Solicitudes
    const nuevaFilaSolicitudes = solicitudesSheet.addRow([
        newRow.fecha,
        newRow.nombreCompleto,
        newRow.numeroDocumento,
        newRow.telefono,
        newRow.correo,
        newRow.direccion,
        newRow.zona,
        newRow.genero,
        newRow.edad,
        newRow.rangoEdad,
        newRow.regimenSalud,
        newRow.tipoDiscapacidad,
        newRow.vca,
        newRow.condicionEspecial,
        newRow.tema,
        newRow.funcionario,
        newRow.responsableFiltro,
        newRow.yaAtendido,
        newRow.observaciones
    ]);

    // Aplicar color a toda la fila si corresponde
    if (colorFondo) {
        nuevaFilaSolicitudes.eachCell((cell) => {
            cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: colorFondo }
            };
        });
    }

    // Agregar también a la hoja Búsqueda
    const nuevaFilaBusqueda = busquedaSheet.addRow([
        newRow.fecha,
        newRow.nombreCompleto,
        newRow.numeroDocumento,
        newRow.telefono,
        newRow.correo,
        newRow.direccion,
        newRow.zona,
        newRow.genero,
        newRow.edad,
        newRow.rangoEdad,
        newRow.regimenSalud,
        newRow.tipoDiscapacidad,
        newRow.vca,
        newRow.condicionEspecial,
        newRow.tema,
        newRow.funcionario,
        newRow.responsableFiltro,
        newRow.yaAtendido,
        newRow.observaciones
    ]);

    // Aplicar color también en Búsqueda
    if (colorFondo) {
        nuevaFilaBusqueda.eachCell((cell) => {
            cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: colorFondo }
            };
        });
    }

    // MANTENER AUTOFILTROS
    solicitudesSheet.autoFilter = {
        from: 'A1',
        to: 'S1'
    };

    busquedaSheet.autoFilter = {
        from: 'A6',
        to: 'S6'
    };

    // VOLVER A PROTEGER LAS HOJAS
    await solicitudesSheet.protect(PASSWORD_EDICION, {
        autoFilter: true,
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        formatColumns: false,
        formatRows: false,
        insertColumns: false,
        insertRows: false,
        insertHyperlinks: false,
        deleteColumns: false,
        deleteRows: false,
        sort: true,
        pivotTables: false
    });

    await busquedaSheet.protect(PASSWORD_EDICION, {
        autoFilter: true,
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        formatColumns: false,
        formatRows: false,
        insertColumns: false,
        insertRows: false,
        insertHyperlinks: false,
        deleteColumns: false,
        deleteRows: false,
        sort: true,
        pivotTables: false
    });

    await workbook.xlsx.writeFile(filePath);
}

// Manejar el guardado de solicitudes: Excel local + Google Sheets
ipcMain.handle('guardar-solicitud', async (event, data) => {
    const resultados = {
        escritorio: { success: false, message: '' },
        local: { success: false, message: '' },
        googleSheets: { success: false, message: '' }
    };

    // Intentar guardar en el escritorio
    try {
        await guardarEnExcel(excelPath, data);
        resultados.escritorio.success = true;
        resultados.escritorio.message = 'Guardado en escritorio';
    } catch (error) {
        console.error('Error al guardar en escritorio:', error);
        resultados.escritorio.message = error.message;
    }

    // Intentar guardar en local
    try {
        await guardarEnExcel(excelPathLocal, data);
        resultados.local.success = true;
        resultados.local.message = 'Guardado en carpeta local';
    } catch (error) {
        console.error('Error al guardar en local:', error);
        resultados.local.message = error.message;
    }

    // Preparar datos para Google Sheets
    const datosGoogleSheets = {
        ...data,
        fecha: new Date().toLocaleString('es-CO', {
            timeZone: 'America/Bogota',
            year: 'numeric',
            month: '2-digit',
            day: '2-digit'
        }),
        rangoEdad: calcularRangoEdad(data.edad)
    };

    // Intentar guardar en Google Sheets
    const googleResult = await guardarEnGoogleSheets(datosGoogleSheets);
    resultados.googleSheets = googleResult;

    // Determinar el mensaje final
    if (resultados.googleSheets.success && (resultados.escritorio.success || resultados.local.success)) {
        return {
            success: true,
            message: '✅ Solicitud guardada en Excel y Google Sheets',
            filePath: excelPath
        };
    } else if (resultados.escritorio.success || resultados.local.success) {
        return {
            success: true,
            message: '⚠️ Guardado en Excel (verifica conexión para Google Sheets)',
            filePath: excelPath
        };
    } else {
        return {
            success: false,
            message: '❌ Error al guardar en todas las ubicaciones'
        };
    }
});

// Obtener todos los registros para editar
ipcMain.handle('obtener-registros', async (event) => {
    try {
        let filePath = excelPath;
        if (!fs.existsSync(excelPath) && fs.existsSync(excelPathLocal)) {
            filePath = excelPathLocal;
        }

        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(filePath);
        
        const worksheet = workbook.getWorksheet('Solicitudes');
        const registros = [];
        
        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // Saltar encabezado
            
            registros.push({
                rowNumber: rowNumber,
                fecha: row.getCell(1).value,
                nombreCompleto: row.getCell(2).value || '',
                numeroDocumento: row.getCell(3).value ? row.getCell(3).value.toString() : '',
                telefono: row.getCell(4).value || '',
                correo: row.getCell(5).value || '',
                direccion: row.getCell(6).value || '',
                zona: row.getCell(7).value || '',
                genero: row.getCell(8).value || '',
                edad: row.getCell(9).value || '',
                rangoEdad: row.getCell(10).value || '',
                regimenSalud: row.getCell(11).value || '',
                tipoDiscapacidad: row.getCell(12).value || '',
                vca: row.getCell(13).value || '',
                condicionEspecial: row.getCell(14).value || '',
                tema: row.getCell(15).value || '',
                funcionario: row.getCell(16).value || '',
                responsableFiltro: row.getCell(17).value || '',
                yaAtendido: row.getCell(18).value || '',
                observaciones: row.getCell(19).value || ''
            });
        });
        
        return registros;
        
    } catch (error) {
        console.error('Error al obtener registros:', error);
        return [];
    }
});

// 🆕 ACTUALIZAR REGISTRO (Excel + Google Sheets)
ipcMain.handle('actualizar-registro', async (event, { rowNumber, data, numeroDocumentoOriginal }) => {
    const resultados = {
        escritorio: { success: false, message: '' },
        local: { success: false, message: '' },
        googleSheets: { success: false, message: '' }
    };

    // Actualizar en escritorio
    try {
        await actualizarRegistroEnExcel(excelPath, rowNumber, data);
        resultados.escritorio.success = true;
        resultados.escritorio.message = 'Actualizado en escritorio';
    } catch (error) {
        console.error('Error al actualizar en escritorio:', error);
        resultados.escritorio.message = error.message;
    }

    // Actualizar en local
    try {
        if (fs.existsSync(excelPathLocal)) {
            await actualizarRegistroEnExcel(excelPathLocal, rowNumber, data);
            resultados.local.success = true;
            resultados.local.message = 'Actualizado en local';
        }
    } catch (error) {
        console.error('Error al actualizar en local:', error);
        resultados.local.message = error.message;
    }

    // 🆕 ACTUALIZAR EN GOOGLE SHEETS (usando número de documento como clave)
    const datosGoogleSheets = {
        ...data,
        rangoEdad: calcularRangoEdad(data.edad)
    };

    const googleResult = await actualizarEnGoogleSheets(numeroDocumentoOriginal, datosGoogleSheets);
    resultados.googleSheets = googleResult;

    // Determinar mensaje final
    if (resultados.googleSheets.success && (resultados.escritorio.success || resultados.local.success)) {
        return { 
            success: true, 
            message: '✅ Registro actualizado en Excel y Google Sheets' 
        };
    } else if (resultados.escritorio.success || resultados.local.success) {
        return { 
            success: true, 
            message: '⚠️ Actualizado en Excel (verifica conexión para Google Sheets)' 
        };
    } else {
        return { 
            success: false, 
            message: '❌ Error al actualizar en todas las ubicaciones' 
        };
    }
});

async function actualizarRegistroEnExcel(filePath, rowNumber, data) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(filePath);
    
    const solicitudesSheet = workbook.getWorksheet('Solicitudes');
    const busquedaSheet = workbook.getWorksheet('Búsqueda');

    await solicitudesSheet.unprotect(PASSWORD_EDICION);
    await busquedaSheet.unprotect(PASSWORD_EDICION);

    const rangoEdad = calcularRangoEdad(data.edad);
    const colorFondo = obtenerColorCondicion(data.condicionEspecial);

    // Actualizar en Solicitudes (TODO EN MAYÚSCULAS)
    const row = solicitudesSheet.getRow(rowNumber);
    
    // ✅ Actualizar celda por celda en lugar de usar row.values
    row.getCell(1).value = data.fecha;
    row.getCell(2).value = data.nombreCompleto.toUpperCase();
    row.getCell(3).value = data.numeroDocumento.toUpperCase();
    row.getCell(4).value = data.telefono.toUpperCase();
    row.getCell(5).value = data.correo.toUpperCase();
    row.getCell(6).value = data.direccion.toUpperCase();
    row.getCell(7).value = data.zona.toUpperCase();
    row.getCell(8).value = data.genero.toUpperCase();
    row.getCell(9).value = data.edad.toString();
    row.getCell(10).value = rangoEdad;
    row.getCell(11).value = data.regimenSalud.toUpperCase();
    row.getCell(12).value = data.tipoDiscapacidad.toUpperCase();
    row.getCell(13).value = data.vca.toUpperCase();
    row.getCell(14).value = data.condicionEspecial.toUpperCase();
    row.getCell(15).value = data.tema.toUpperCase();
    row.getCell(16).value = data.funcionario.toUpperCase();
    row.getCell(17).value = data.responsableFiltro.toUpperCase();
    row.getCell(18).value = data.yaAtendido.toUpperCase();
    row.getCell(19).value = (data.observaciones || '').toUpperCase();
    
    row.commit(); // ✅ Confirmar los cambios

    // Aplicar color
    if (colorFondo) {
        row.eachCell((cell) => {
            cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: colorFondo }
            };
        });
    } else {
        row.eachCell((cell) => {
            cell.fill = null;
        });
    }

    // Actualizar también en Búsqueda (misma fila ajustada)
    const busquedaRowNumber = rowNumber - 1 + 7; // Ajuste por encabezados de Búsqueda
    const busquedaRow = busquedaSheet.getRow(busquedaRowNumber);
    
    // ✅ Actualizar celda por celda
    busquedaRow.getCell(1).value = data.fecha;
    busquedaRow.getCell(2).value = data.nombreCompleto.toUpperCase();
    busquedaRow.getCell(3).value = data.numeroDocumento.toUpperCase();
    busquedaRow.getCell(4).value = data.telefono.toUpperCase();
    busquedaRow.getCell(5).value = data.correo.toUpperCase();
    busquedaRow.getCell(6).value = data.direccion.toUpperCase();
    busquedaRow.getCell(7).value = data.zona.toUpperCase();
    busquedaRow.getCell(8).value = data.genero.toUpperCase();
    busquedaRow.getCell(9).value = data.edad.toString();
    busquedaRow.getCell(10).value = rangoEdad;
    busquedaRow.getCell(11).value = data.regimenSalud.toUpperCase();
    busquedaRow.getCell(12).value = data.tipoDiscapacidad.toUpperCase();
    busquedaRow.getCell(13).value = data.vca.toUpperCase();
    busquedaRow.getCell(14).value = data.condicionEspecial.toUpperCase();
    busquedaRow.getCell(15).value = data.tema.toUpperCase();
    busquedaRow.getCell(16).value = data.funcionario.toUpperCase();
    busquedaRow.getCell(17).value = data.responsableFiltro.toUpperCase();
    busquedaRow.getCell(18).value = data.yaAtendido.toUpperCase();
    busquedaRow.getCell(19).value = (data.observaciones || '').toUpperCase();
    
    busquedaRow.commit(); // ✅ Confirmar los cambios
    
    if (colorFondo) {
        busquedaRow.eachCell((cell) => {
            cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: colorFondo }
            };
        });
    } else {
        busquedaRow.eachCell((cell) => {
            cell.fill = null;
        });
    }

    // Mantener autofiltros
    solicitudesSheet.autoFilter = { from: 'A1', to: 'S1' };
    busquedaSheet.autoFilter = { from: 'A6', to: 'S6' };

    await solicitudesSheet.protect(PASSWORD_EDICION, {
        autoFilter: true,
        selectLockedCells: true,
        selectUnlockedCells: true,
        sort: true
    });

    await busquedaSheet.protect(PASSWORD_EDICION, {
        autoFilter: true,
        selectLockedCells: true,
        selectUnlockedCells: true,
        sort: true
    });

    await workbook.xlsx.writeFile(filePath);
}

// Buscar solicitudes (para el modo búsqueda)
ipcMain.handle('buscar-solicitudes', async (event, searchTerm) => {
    try {
        let filePath = excelPath;
        if (!fs.existsSync(excelPath) && fs.existsSync(excelPathLocal)) {
            filePath = excelPathLocal;
        }

        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(filePath);
        
        const worksheet = workbook.getWorksheet('Solicitudes');
        const resultados = [];
        
        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // Saltar encabezado
            
            const rowData = {
                rowNumber: rowNumber,
                fecha: row.getCell(1).value,
                nombreCompleto: row.getCell(2).value || '',
                numeroDocumento: row.getCell(3).value ? row.getCell(3).value.toString() : '',
                telefono: row.getCell(4).value || '',
                yaAtendido: row.getCell(18).value || ''
            };
            
            const searchIn = `${rowData.nombreCompleto} ${rowData.numeroDocumento} ${rowData.telefono}`.toLowerCase();
            
            if (searchIn.includes(searchTerm.toLowerCase())) {
                resultados.push(rowData);
            }
        });
        
        return resultados;
        
    } catch (error) {
        console.error('Error al buscar:', error);
        return [];
    }
});

// 🆕 BUSCAR REGISTRO ESPECÍFICO PARA EDITAR (por nombre o cédula)
ipcMain.handle('buscar-registro-para-editar', async (event, searchTerm) => {
    try {
        let filePath = excelPath;
        if (!fs.existsSync(excelPath) && fs.existsSync(excelPathLocal)) {
            filePath = excelPathLocal;
        }

        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.readFile(filePath);
        
        const worksheet = workbook.getWorksheet('Solicitudes');
        const resultados = [];
        
        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // Saltar encabezado
            
            const nombreCompleto = (row.getCell(2).value || '').toString().toUpperCase();
            const numeroDocumento = (row.getCell(3).value || '').toString().toUpperCase();
            const searchUpper = searchTerm.toUpperCase();
            
            // Buscar por nombre completo o número de documento
            if (nombreCompleto.includes(searchUpper) || numeroDocumento.includes(searchUpper)) {
                resultados.push({
                    rowNumber: rowNumber,
                    fecha: row.getCell(1).value,
                    nombreCompleto: row.getCell(2).value || '',
                    numeroDocumento: row.getCell(3).value ? row.getCell(3).value.toString() : '',
                    telefono: row.getCell(4).value || '',
                    correo: row.getCell(5).value || '',
                    direccion: row.getCell(6).value || '',
                    zona: row.getCell(7).value || '',
                    genero: row.getCell(8).value || '',
                    edad: row.getCell(9).value || '',
                    rangoEdad: row.getCell(10).value || '',
                    regimenSalud: row.getCell(11).value || '',
                    tipoDiscapacidad: row.getCell(12).value || '',
                    vca: row.getCell(13).value || '',
                    condicionEspecial: row.getCell(14).value || '',
                    tema: row.getCell(15).value || '',
                    funcionario: row.getCell(16).value || '',
                    responsableFiltro: row.getCell(17).value || '',
                    yaAtendido: row.getCell(18).value || '',
                    observaciones: row.getCell(19).value || ''
                });
            }
        });
        
        return resultados;
        
    } catch (error) {
        console.error('Error al buscar registro para editar:', error);
        return [];
    }
});

// Abrir el archivo Excel
ipcMain.handle('abrir-excel', async () => {
    const { shell } = require('electron');
    try {
        await shell.openPath(excelPath);
        return { success: true };
    } catch (error) {
        return { success: false, message: 'No se pudo abrir el archivo Excel' };
    }
});

// Obtener la ruta del archivo Excel
ipcMain.handle('obtener-ruta-excel', async () => {
    return excelPath;
});

app.whenReady().then(async () => {
    await initializeExcel();
    createWindow();

    app.on('activate', function () {
        if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
});

app.on('window-all-closed', function () {
    if (process.platform !== 'darwin') app.quit();
});