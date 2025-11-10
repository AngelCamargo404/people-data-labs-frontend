self.importScripts('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js');

self.onmessage = function(e) {
  const { data, id } = e.data;
  
  try {
    // Dividir datos en chunks para no bloquear
    const CHUNK_SIZE = 50000;
    const workbook = XLSX.utils.book_new();
    let sheetIndex = 1;
    let currentChunk = [];
    
    for (let i = 0; i < data.length; i++) {
      currentChunk.push({
        Nombre: data[i].name || 'No disponible',
        Email: data[i].email ? data[i].email.join(', ') : 'No disponible',
        Teléfono: data[i].phone ? data[i].phone.join(', ') : 'No disponible',
        LinkedIn: data[i].linkedin || 'No disponible',
        Dirección: data[i].address || 'No disponible',
      });
      
      // Crear nueva hoja cada CHUNK_SIZE registros
      if (currentChunk.length >= CHUNK_SIZE || i === data.length - 1) {
        const worksheet = XLSX.utils.json_to_sheet(currentChunk);
        XLSX.utils.book_append_sheet(workbook, worksheet, `Datos_${sheetIndex}`);
        currentChunk = [];
        sheetIndex++;
        
        // Reportar progreso
        self.postMessage({ 
          type: 'progress', 
          progress: Math.round((i / data.length) * 100),
          id 
        });
      }
    }
    
    // Generar blob
    const excelBuffer = XLSX.write(workbook, { 
      bookType: 'xlsx', 
      type: 'array',
      compression: true
    });
    
    const blob = new Blob([excelBuffer], { 
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
    });
    
    self.postMessage({ blob, id, type: 'complete' });
    
  } catch (error) {
    self.postMessage({ error: error.message, id, type: 'error' });
  }
};