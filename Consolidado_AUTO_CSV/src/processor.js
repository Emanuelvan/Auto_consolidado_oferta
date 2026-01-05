import * as XLSX from 'xlsx';

// --- FUNCIÓN DE LIMPIEZA MAESTRA ---
// Esta función recorre cada celda y elimina Enter, Returns y separadores de línea raros (\u2028)
const limpiarMatriz = (data) => {
    return data.map(row => {
        return row.map(cell => {
            if (typeof cell === 'string') {
                // Reemplaza \r (Return), \n (Enter), \u2028 (Line Separator) y \u2029 (Paragraph Separator) por un espacio
                return cell.replace(/[\r\n\u2028\u2029]+/g, " ").trim();
            }
            return cell;
        });
    });
};

// --- FUNCIÓN 1: CAMPAÑAS NORMALES ---
export async function extraerDatosMultiplesCampañas(archivo, campañasSeleccionadas, fechaUsuarioInicio, fechaUsuarioFin, incluirVigentes) {
    
    const data = await archivo.arrayBuffer();
    const workbook = XLSX.read(data, { type: 'array', cellDates: true });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];

    // Obtenemos la data cruda
    let rawData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });

    // 1. LIMPIEZA INICIAL: Eliminamos saltos de línea dentro de las celdas
    rawData = limpiarMatriz(rawData);

    // Encontrar fila de encabezado
    let headerRowIndex = rawData.findIndex(row => 
        row[0] && row[0].toString().toUpperCase().includes('EVENTO')
    );

    if (headerRowIndex === -1) throw new Error("No se encontró la fila de encabezados 'EVENTO/VIGENCIAS'");

    const campañasTarget = campañasSeleccionadas.map(c => c.trim().toLowerCase());

    const normalizarFecha = (fechaInput) => {
        if (!fechaInput) return null;
        const fecha = new Date(fechaInput.toString().includes('T') ? fechaInput : fechaInput + 'T00:00:00');
        return new Date(fecha.getFullYear(), fecha.getMonth(), fecha.getDate()).getTime();
    };

    const inicioUsuario = normalizarFecha(fechaUsuarioInicio);
    const finUsuario = normalizarFecha(fechaUsuarioFin);

    // Filtrar Filas
    const filasFiltradas = rawData.filter((row, index) => {
        if (index <= headerRowIndex) return false;

        const cellCampaña = row[0] ? row[0].toString().trim().toLowerCase() : "";
        if (!campañasTarget.includes(cellCampaña)) return false;

        const cellInicio = row[10]; // K
        const cellFin = row[11];    // L

        if (!cellInicio || !cellFin) return false;

        const inicioFila = new Date(cellInicio);
        const finFila = new Date(cellFin);
        
        // Validación extra por si la limpieza de strings afectó el formato fecha (raro pero posible)
        if (isNaN(inicioFila.getTime()) || isNaN(finFila.getTime())) return false;

        const startRow = new Date(inicioFila.getFullYear(), inicioFila.getMonth(), inicioFila.getDate()).getTime();
        const endRow = new Date(finFila.getFullYear(), finFila.getMonth(), finFila.getDate()).getTime();

        if (incluirVigentes) {
            return (startRow <= finUsuario) && (endRow >= inicioUsuario);
        } else {
            return (startRow >= inicioUsuario) && (endRow <= finUsuario);
        }
    });

    // Selección de Columnas
    const seleccionarColumnas = (filaCompleta) => {
        return [
            ...filaCompleta.slice(0, 9),    // A - I
            ...filaCompleta.slice(10, 13),  // K - M
            ...filaCompleta.slice(15, 42),  // P - AQ
            ...filaCompleta.slice(47, 49),  // AV - AW
            ...filaCompleta.slice(50, 52),  // AY - AZ
            ...filaCompleta.slice(52, 55),  
            ...filaCompleta.slice(56, 58),  
            ...filaCompleta.slice(58, 60),  
            ...filaCompleta.slice(61, 63),  
            ...filaCompleta.slice(64, 78)  
        ];
    };

    const filaEncabezadoOriginal = rawData[headerRowIndex];
    const nuevoEncabezado = seleccionarColumnas(filaEncabezadoOriginal);
    const nuevosDatos = filasFiltradas.map(fila => seleccionarColumnas(fila));
    const datasetParaCSV = [nuevoEncabezado, ...nuevosDatos];

    const hojaSalida = XLSX.utils.aoa_to_sheet(datasetParaCSV);
    return XLSX.utils.sheet_to_csv(hojaSalida);
}

// --- FUNCIÓN 2: SODIMAC DINÁMICOS ---
export async function extraerBannersSodimac(archivo) {
    const data = await archivo.arrayBuffer();
    const workbook = XLSX.read(data, { type: 'array' });

    const nombreHoja = workbook.SheetNames.find(name => name.trim().toLowerCase() === 'banners');

    if (!nombreHoja) {
        throw new Error("No se encontró una hoja llamada 'Banners' en este Excel.");
    }

    const worksheet = workbook.Sheets[nombreHoja];

    // Obtenemos matriz cruda
    let rawData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" });
    
    if (rawData.length === 0) throw new Error("La hoja 'Banners' está vacía.");

    // LIMPIEZA CRÍTICA: Aquí es donde se arreglan las tablas rotas
    // Eliminamos cualquier Enter que venga dentro de las descripciones de los banners
    const cleanData = limpiarMatriz(rawData);

    // Generar CSV desde la data limpia
    const hojaNueva = XLSX.utils.aoa_to_sheet(cleanData);
    const csvOutput = XLSX.utils.sheet_to_csv(hojaNueva);

    return csvOutput;
}