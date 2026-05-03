function importarAlumnosDesdeExcel(file) {
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = function (e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const worksheet = workbook.Sheets[workbook.SheetNames[0]];
            
            // Leemos todas las filas
            const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

            // Filtramos filas vacías para evitar errores visuales
            const filasValidas = rows.filter(row => row[0] && row[1]);

            const nuevosAlumnos = filasValidas.map((row, index) => {
                // EXPLICACIÓN DE LAS COLUMNAS SEGÚN TU IMAGEN:
                // row[0] -> Columna A (Matrícula: 2020472...)
                // row[1] -> Columna B (Nombre: GONZALEZ HERNANDEZ...)
                // row[4] -> Columna E (Carrera: ITS, IMA, IME...)
                
                return {
                    id: alumnoIdCounter++,
                    numeroLista: index + 1, 
                    nombre: String(row[1] || '').trim(),
                    matricula: String(row[0] || '').trim(),
                    carrera: String(row[4] || 'S/C').trim(),
                    materiasInscritas: [],
                    promedioGeneral: "0.00",
                    oportunidad: 'Sin calificaciones'
                };
            });

            alumnos = nuevosAlumnos; // Reemplazamos para evitar duplicados vacíos
            guardarDatos();
            renderAlumnos(); 
            showToast(`¡Éxito! ${nuevosAlumnos.length} alumnos detectados`, 'success');
        } catch (err) {
            console.error("Error detallado:", err);
            showToast('Error al leer las columnas del Excel', 'error');
        }
    };
    reader.readAsArrayBuffer(file);
}