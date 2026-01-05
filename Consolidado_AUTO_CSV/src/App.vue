<template>
  <div class="container">
    <h1>Extractor Figma Plugin</h1>

    <div class="card upload-section">
      <p>1. Carga el Excel actualizado</p>
      <input type="file" @change="handleFileUpload" accept=".xlsx" />
    </div>

    <div v-if="archivoCargado" class="controls-section">
      
      <div class="special-mode">
          <label class="switch-label">
              <input type="checkbox" v-model="modoSodimac" />
              <span class="mode-title">
                  <strong>Activar modo: Sodimac Dinámicos</strong>
                  <small style="display:block; color:#666; font-weight:normal;">
                      (Extrae toda la hoja "Banners" sin filtrar por fecha)
                  </small>
              </span>
          </label>
      </div>

      <hr class="separator" v-if="modoSodimac" />

      <div v-if="!modoSodimac" class="standard-controls">
          <div class="control-group">
            <p>2. Selecciona las Campañas</p>
            <div class="custom-dropdown">
              <button @click="toggleDropdown" class="dropdown-btn">
                {{ textoBotonDropdown }}
                <span class="arrow">▼</span>
              </button>
              <div v-if="dropdownAbierto" class="dropdown-content">
                <label class="select-all" v-if="listaCampanas.length > 0">
                   <input type="checkbox" @change="toggleAll" :checked="todasSeleccionadas"/> 
                   <b>Seleccionar todas</b>
                </label>
                <div v-for="c in listaCampanas" :key="c" class="checkbox-item">
                  <label>
                    <input type="checkbox" :value="c" v-model="campanasSeleccionadas" />
                    {{ c }}
                  </label>
                </div>
              </div>
            </div>
          </div>

          <div class="control-group">
            <p>3. Rango de Fechas</p>
            <div class="date-row">
              <input type="date" v-model="fechaInicio" />
              <span class="separator">a</span>
              <input type="date" v-model="fechaFin" />
            </div>
            
            <div class="checkbox-option">
                <label>
                    <input type="checkbox" v-model="incluirVigentes" />
                    Incluir piezas vigentes (Modo Extendido)
                </label>
            </div>
          </div>
      </div>

      <button 
        @click="ejecutarExtraccion" 
        class="action-btn"
        :class="{ 'btn-sodimac': modoSodimac }"
        :disabled="botonDeshabilitado"
      >
        {{ textoBotonAccion }}
      </button>

    </div>
  </div>
</template>

<script setup>
import { ref, computed } from 'vue';
import * as XLSX from 'xlsx';
// Importamos AMBAS funciones
import { extraerDatosMultiplesCampañas, extraerBannersSodimac } from './processor';

const archivoCargado = ref(null);
const listaCampanas = ref([]);
const campanasSeleccionadas = ref([]);
const fechaInicio = ref('');
const fechaFin = ref('');
const dropdownAbierto = ref(false);
const incluirVigentes = ref(false);

// NUEVO ESTADO
const modoSodimac = ref(false);

const textoBotonDropdown = computed(() => {
  if (campanasSeleccionadas.value.length === 0) return "Seleccionar...";
  if (campanasSeleccionadas.value.length === 1) return campanasSeleccionadas.value[0];
  return `${campanasSeleccionadas.value.length} campañas seleccionadas`;
});

const todasSeleccionadas = computed(() => {
    return listaCampanas.value.length > 0 && campanasSeleccionadas.value.length === listaCampanas.value.length;
});

// Computed para validar el botón según el modo
const botonDeshabilitado = computed(() => {
    if (modoSodimac.value) return false; // En modo Sodimac siempre está activo si hay archivo
    return campanasSeleccionadas.value.length === 0 || !fechaInicio.value;
});

const textoBotonAccion = computed(() => {
    return modoSodimac.value ? 'EXTRAER HOJA "BANNERS"' : 'GENERAR CSV CAMPAÑAS';
});

const handleFileUpload = async (event) => {
  const file = event.target.files[0];
  archivoCargado.value = file;
  campanasSeleccionadas.value = []; 

  // Leemos para sacar campañas (para el modo normal)
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data);
  // Asumimos hoja 1 para campañas
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const json = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  
  const headerIndex = json.findIndex(row => row[0] && row[0].toString().includes('EVENTO'));
  
  if (headerIndex !== -1) {
      const campañas = new Set();
      json.slice(headerIndex + 1).forEach(row => {
        if (row[0]) campañas.add(row[0].toString().trim());
      });
      listaCampanas.value = Array.from(campañas).sort();
  }
};

const toggleDropdown = () => dropdownAbierto.value = !dropdownAbierto.value;

const toggleAll = (e) => {
    if (e.target.checked) {
        campanasSeleccionadas.value = [...listaCampanas.value];
    } else {
        campanasSeleccionadas.value = [];
    }
}

const ejecutarExtraccion = async () => {
  try {
    let csvContent = "";
    let fileName = "";

    if (modoSodimac.value) {
        // --- MODO SODIMAC DINÁMICOS ---
        csvContent = await extraerBannersSodimac(archivoCargado.value);
        fileName = "Sodimac_Dinamicos_Banners.csv";
    } else {
        // --- MODO NORMAL (CAMPAÑAS) ---
        csvContent = await extraerDatosMultiplesCampañas(
            archivoCargado.value, 
            campanasSeleccionadas.value, 
            fechaInicio.value, 
            fechaFin.value,
            incluirVigentes.value
        );
        const modo = incluirVigentes.value ? 'Vigentes' : 'Estricto';
        fileName = `Figma_${campanasSeleccionadas.value.length}Campañas_${modo}.csv`;
    }

    // --- SOLUCIÓN DEFINITIVA DE CODIFICACIÓN (BYTES REALES) ---
    
    // 1. Convertimos el texto (String) a una matriz de bytes (Uint8Array) usando codificación UTF-8 pura.
    const encoder = new TextEncoder();
    const dataBytes = encoder.encode(csvContent);

    // 2. Creamos manualmente la marca BOM en bytes (0xEF, 0xBB, 0xBF)
    // Esto es universal para Excel, VS Code, Windows y Mac.
    const bom = new Uint8Array([0xEF, 0xBB, 0xBF]);

    // 3. Unimos los bytes del BOM + los bytes del contenido
    const blob = new Blob([bom, dataBytes], { type: 'text/csv;charset=utf-8;' });
    
    // 4. Descargar
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = fileName;
    link.click();
    
  } catch (error) {
    alert("Error: " + error.message);
  }
};
</script>

<style scoped>
.container { max-width: 500px; margin: 0 auto; font-family: sans-serif; padding: 20px; }
.card { background: #f9f9f9; padding: 15px; border-radius: 8px; margin-bottom: 20px; border: 1px solid #ddd; }
.controls-section { display: flex; flex-direction: column; gap: 20px; }

/* Estilos especiales para el Toggle de Sodimac */
.special-mode {
    background: #e3f2fd; /* Azul clarito para destacar */
    padding: 15px;
    border-radius: 6px;
    border: 1px solid #90caf9;
}
.switch-label {
    display: flex;
    align-items: center;
    cursor: pointer;
    gap: 12px;
}
.switch-label input[type="checkbox"] {
    width: 20px;
    height: 20px;
}
.mode-title { font-size: 16px; color: #1565c0; }

.standard-controls { display: flex; flex-direction: column; gap: 20px; animation: fadeIn 0.3s ease-in; }

@keyframes fadeIn {
    from { opacity: 0; transform: translateY(-10px); }
    to { opacity: 1; transform: translateY(0); }
}

/* Reutilización de estilos anteriores */
.custom-dropdown { position: relative; width: 100%; }
.dropdown-btn {
  width: 100%; padding: 10px; background: white; border: 1px solid #ccc;
  border-radius: 4px; text-align: left; cursor: pointer; display: flex; justify-content: space-between;
}
.dropdown-content {
  position: absolute; top: 100%; left: 0; right: 0;
  background: white; border: 1px solid #ccc; border-radius: 4px;
  max-height: 250px; overflow-y: auto; z-index: 10; box-shadow: 0 4px 6px rgba(0,0,0,0.1);
}
.checkbox-item, .select-all { padding: 8px 12px; display: block; cursor: pointer; }
.checkbox-item:hover { background-color: #f0f0f0; }
.checkbox-item input { margin-right: 10px; }
.select-all { border-bottom: 1px solid #eee; background: #fafafa; }
.date-row { display: flex; gap: 10px; align-items: center; }
.date-row input { flex: 1; padding: 8px; border: 1px solid #ccc; border-radius: 4px; }
.checkbox-option { margin-top: 10px; font-size: 0.9em; color: #555; background: #fff; padding: 10px; border: 1px solid #eee; border-radius: 4px; }
.checkbox-option label { display: flex; align-items: center; cursor: pointer; gap: 8px; }

/* Botones */
.action-btn {
  background: #2c3e50; color: white; padding: 15px; border: none;
  border-radius: 6px; font-size: 16px; cursor: pointer; transition: background 0.3s;
}
.action-btn:hover { background: #34495e; }
.action-btn:disabled { background: #95a5a6; cursor: not-allowed; }

/* Botón diferente para modo Sodimac */
.btn-sodimac {
    background: #1976d2;
}
.btn-sodimac:hover {
    background: #1565c0;
}
</style>