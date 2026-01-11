const { contextBridge, ipcRenderer } = require('electron');

// Exponer APIs seguras al renderer
contextBridge.exposeInMainWorld('electronAPI', {
  // Guardar nueva solicitud
  guardarSolicitud: (data) => ipcRenderer.invoke('guardar-solicitud', data),
  
  // Abrir archivo Excel
  abrirExcel: () => ipcRenderer.invoke('abrir-excel'),
  
  // Obtener ruta del Excel
  obtenerRutaExcel: () => ipcRenderer.invoke('obtener-ruta-excel'),
  
  // 🆕 Obtener todos los registros (para modo edición)
  obtenerRegistros: () => ipcRenderer.invoke('obtener-registros'),
  
  // 🆕 Actualizar un registro existente
  actualizarRegistro: (params) => ipcRenderer.invoke('actualizar-registro', params),
  
  // 🆕 Buscar registros para el modo búsqueda general
  buscarSolicitudes: (searchTerm) => ipcRenderer.invoke('buscar-solicitudes', searchTerm),
  
  // 🆕 Buscar registro específico para editar (por nombre o cédula)
  buscarRegistroParaEditar: (searchTerm) => ipcRenderer.invoke('buscar-registro-para-editar', searchTerm)
});