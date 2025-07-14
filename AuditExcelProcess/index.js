// Modulos necesarios
const express = require('express');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const csv = require('csv-parser');
const fs = require('fs');

const app = express();

app.use(express.json({ limit: '100mb' }));
app.use(express.urlencoded({ extended: true, limit: '100mb' }));

const port = 3000;

const expectedColumnsData = ['AuditID_', 'UserType_', 'UserID_', 'Module_', 'Event_', 'Message_', '_Start', '_End', 'Time_'];
const expectedColumnsCatalog = ['Elemento', 'Tabla'];
// Configuracion de multer

const storage = multer.diskStorage({
  destination: 'uploads/',
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1e9);
    cb(null, uniqueSuffix + path.extname(file.originalname));
  },
});

const upload = multer({
  storage,
  limits: {
    fileSize: 100 * 1024 * 1024, // 100 MB
  },
});

// Ruta para subir y procesar el excel

app.post('/upload', upload.single('excel'), (req, res) => {
  try {
    const workbook = xlsx.readFile(req.file.path);

    // Obtener Datos Audit
    const sheetNameData = workbook.SheetNames[0];
    const sheetData = workbook.Sheets[sheetNameData];
    const data = xlsx.utils.sheet_to_json(sheetData);

    //Obtener Datos Catalogo
    const sheetNameCatalog = workbook.SheetNames[1];
    const sheetDataCatalog = workbook.Sheets[sheetNameCatalog];
    const dataCatalog = xlsx.utils.sheet_to_json(sheetDataCatalog);

    // Leer encabezados reales (de la primera fila de datos)
    const headersData = Object.keys(data[0] || {});
    const headersCatalog = Object.keys(dataCatalog[0] || {});

    // Validar encabezados Data
    const missingColumnsData = expectedColumnsData.filter((col) => !headersData.includes(col));
    if (missingColumnsData.length > 0) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({
        success: false,
        message: 'Columnas faltantes en el archivo Excel pestaña Data',
        missingColumns,
      });
    }

    // Validar encabezados Catalogo
    const missingColumnsCatalog = expectedColumnsCatalog.filter((col) => !headersCatalog.includes(col));
    if (missingColumnsCatalog.length > 0) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({
        success: false,
        message: 'Columnas faltantes en el archivo Excel pestaña Catalogo',
        missingColumnsCatalog,
      });
    }

    //Extraccion Datos
    const dataConDatosExtraidos = data.map((row) => {
      const mensaje = row.Message_ || '';

      // Regex para registros importados
      const matchImportados = mensaje.match(/importado\s+(\d+)\s+registros/i);
      const registrosImportados = matchImportados ? parseInt(matchImportados[1]) : null;

      // Regex para nombre de tabla directo (por si aparece)
      const matchTabla = mensaje.match(/tabla\s+([a-zA-Z0-9_]+)/i);
      const tablaDirecta = matchTabla ? matchTabla[1] : null;

      // Regex para nombre del reporte entre corchetes
      const matchReporte = mensaje.match(/report\s+(?:\[([^\]]+)\]|'([^']+)')/i);
      const reporte = matchReporte ? matchReporte[1] || matchReporte[2] : null;

      // Buscar en dataCatalog el reporte y obtener su tabla
      let tablaPorReporte = null;
      if (reporte) {
        const catalogMatch = dataCatalog.find((c) => c.Elemento?.trim().toLowerCase() === reporte.trim().toLowerCase());
        tablaPorReporte = catalogMatch ? catalogMatch.Tabla : null;
      }

      return {
        ...row,
        RegistrosImportados: registrosImportados,
        Tabla: tablaDirecta || tablaPorReporte,
        Reporte: reporte,
      };
    });

    //Escribir en el excel datos extraidos
    const wb = xlsx.utils.book_new();
    const ws = xlsx.utils.json_to_sheet(dataConDatosExtraidos);
    xlsx.utils.book_append_sheet(wb, ws, 'Resultados');

    // Escribir el Excel a un buffer en lugar de guardarlo en disco
    const buffer = xlsx.write(wb, { bookType: 'xlsx', type: 'buffer', compression: true });

    // Eliminar el archivo subido
    if (req.file.path) {
      fs.unlinkSync(req.file.path);
    }

    // Enviar el archivo como descarga
    res.setHeader('Content-Disposition', 'attachment; filename=resultado.xlsx');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.send(buffer);
  } catch (e) {
    res.status(500).json({ success: false, message: 'Error procesando archivo: ' + e, e });
  }
});

// Función para leer CSV como array de objetos
const parseCSV = (filePath) => {
  return new Promise((resolve, reject) => {
    const results = [];
    fs.createReadStream(filePath)
      .pipe(csv())
      .on('data', (data) => results.push(data))
      .on('end', () => resolve(results))
      .on('error', (err) => reject(err));
  });
};

app.post('/upload/compare', upload.fields([{ name: 'file1' }, { name: 'file2' }]), async (req, res) => {
  try {
    const file1Path = req.files['file1'][0].path;
    const file2Path = req.files['file2'][0].path;

    const [data1, data2] = await Promise.all([parseCSV(file1Path), parseCSV(file2Path)]);

    // Eliminar archivos temporales
    fs.unlinkSync(file1Path);
    fs.unlinkSync(file2Path);

    const key = 'id'; // Cambia esto si usas otra columna como clave primaria

    const map1 = new Map(data1.map((row) => [row[key], row]));
    const map2 = new Map(data2.map((row) => [row[key], row]));

    const differences = [];

    // Verificar diferencias
    for (const [id, row1] of map1.entries()) {
      const row2 = map2.get(id);
      if (!row2) {
        differences.push({ id, tipo: 'FILA_FALTANTE_EN_FILE2', detalles: JSON.stringify(row1) });
        continue;
      }

      // Comparar campo por campo
      const difCampos = {};
      for (const campo in row1) {
        if (row1[campo] !== row2[campo]) {
          difCampos[campo] = `File1: ${row1[campo]} | File2: ${row2[campo]}`;
        }
      }

      if (Object.keys(difCampos).length > 0) {
        differences.push({ id, tipo: 'CAMPOS_DIFERENTES', detalles: JSON.stringify(difCampos) });
      }
    }

    // Verificar si hay filas en file2 que no están en file1
    for (const [id, row2] of map2.entries()) {
      if (!map1.has(id)) {
        differences.push({ id, tipo: 'FILA_FALTANTE_EN_FILE1', detalles: JSON.stringify(row2) });
      }
    }

    // Crear archivo Excel
    const wb = xlsx.utils.book_new();
    const ws = xlsx.utils.json_to_sheet(differences);
    xlsx.utils.book_append_sheet(wb, ws, 'Diferencias');

    const outputPath = path.join(__dirname, 'uploads', 'diferencias.xlsx');
    xlsx.writeFile(wb, outputPath);

    res.download(outputPath, 'diferencias.xlsx', (err) => {
      if (err) {
        console.error('Error al enviar archivo:', err);
        res.status(500).send('Error al enviar el archivo');
      } else {
        fs.unlinkSync(outputPath); // Limpieza
      }
    });
  } catch (err) {
    console.error('Error:', err);
    res.status(500).json({ error: 'Ocurrió un error al procesar los archivos' });
  }
});
app.listen(3000, () => {
  console.log('Servidor en http://localhost:3000');
});

app.listen(port, () => {
  console.log(`🚀 API corriendo en http://localhost:${port}`);
});
