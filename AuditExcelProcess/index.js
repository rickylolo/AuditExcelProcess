// Modulos necesarios
const express = require("express");
const multer = require("multer");
const xlsx = require("xlsx");
const path = require("path");
const csv = require("csv-parser");
const fs = require("fs");

const app = express();

app.use(express.json({ limit: "100mb" }));
app.use(express.urlencoded({ extended: true, limit: "100mb" }));

const port = 3000;

const expectedColumnsData = ["AuditID_", "UserType_", "UserID_", "Module_", "Event_", "Message_", "_Start", "_End", "Time_"];

// Función para leer CSV como array de objetos
function readCSV(filePath) {
  return new Promise((resolve, reject) => {
    const results = [];
    fs.createReadStream(filePath)
      .pipe(csv())
      .on("data", (row) => results.push(row))
      .on("end", () => resolve(results))
      .on("error", (err) => reject(err));
  });
}
// Configuracion de multer

const storage = multer.diskStorage({
  destination: "uploads/",
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + "-" + Math.round(Math.random() * 1e9);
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

app.post("/upload", upload.fields([{ name: "csv" }, { name: "catalog" }]), async (req, res) => {
  try {
    const CSVDataPath = req.files["csv"][0].path;
    const data = await readCSV(CSVDataPath);
    const catalogPath = req.files["catalog"][0].path;
    const workbookCatalog = xlsx.readFile(catalogPath);

    //Obtener Datos Catalogo
    //Pestaña 1 Catalogo Modelo FEMCO
    const sheetNameCatalogModelFEMCO = workbookCatalog.SheetNames[0];
    const sheetDataCatalogModelFEMCO = workbookCatalog.Sheets[sheetNameCatalogModelFEMCO];
    const dataCatalogModelFEMCO = xlsx.utils.sheet_to_json(sheetDataCatalogModelFEMCO);

    //Pestaña 2 Catalogo Modelo FEMCOEP
    const sheetNameCatalogModelFEMCOEP = workbookCatalog.SheetNames[1];
    const sheetDataCatalogModelFEMCOEP = workbookCatalog.Sheets[sheetNameCatalogModelFEMCOEP];
    const dataCatalogModelFEMCOEP = xlsx.utils.sheet_to_json(sheetDataCatalogModelFEMCOEP);

    //Pestaña 3 Catalogo Modelo FEMCOCOMP
    const sheetNameCatalogModelFEMCOCOMP = workbookCatalog.SheetNames[2];
    const sheetDataCatalogModelFEMCOCOMP = workbookCatalog.Sheets[sheetNameCatalogModelFEMCOCOMP];
    const dataCatalogModelFEMCOCOMP = xlsx.utils.sheet_to_json(sheetDataCatalogModelFEMCOCOMP);

    //Pestaña 4 Catalogo Modelo FEMCOVS
    const sheetNameCatalogModelFEMCOVS = workbookCatalog.SheetNames[3];
    const sheetDataCatalogModelFEMCOVS = workbookCatalog.Sheets[sheetNameCatalogModelFEMCOVS];
    const dataCatalogModelFEMCOVS = xlsx.utils.sheet_to_json(sheetDataCatalogModelFEMCOVS);

    const dataCatalog = [...dataCatalogModelFEMCO, ...dataCatalogModelFEMCOEP, ...dataCatalogModelFEMCOCOMP, ...dataCatalogModelFEMCOVS];

    // Leer encabezados reales (de la primera fila de datos)
    const headersData = Object.keys(data[0] || {});

    // Validar encabezados Data
    // const missingColumnsData = expectedColumnsData.filter((col) => !headersData.includes(col));
    // if (missingColumnsData.length > 0) {
    //   fs.unlinkSync(req.files["csv"][0].path);
    //   return res.status(400).json({
    //     success: false,
    //     message: "Columnas faltantes en el archivo Excel",
    //     missingColumnsData,
    //   });
    // }
    const dataConDatosExtraidos = data.map((row) => {
      const mensaje = row.Message_ || "";

      // Regex para registros importados
      const matchImportados = mensaje.match(/imported\s+(\d+)\s+records/i);
      const registrosImportados = matchImportados ? parseInt(matchImportados[1]) : null;

      // Regex para registros actualizados
      const matchActualizados = mensaje.match(/updated\s+(\d+)\s+records/i);
      const registrosActualizados = matchActualizados ? parseInt(matchActualizados[1]) : null;

      // Regex para total de registros
      const matchTotal = mensaje.match(/total\s+of\s+(\d+)\s+records/i);
      const totalRegistros = matchTotal ? parseInt(matchTotal[1]) : null;

      // Regex para nombre de tabla
      const matchTabla = mensaje.match(/into\s+the\s+table\s+([a-zA-Z0-9_]+)/i);
      const tablaDirecta = matchTabla ? matchTabla[1] : null;

      // Regex para nombre del reporte (mantienes el existente si aplica)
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
        RegistrosActualizados: registrosActualizados,
        TotalRegistros: totalRegistros,
        Tabla: tablaDirecta || tablaPorReporte,
        Reporte: reporte,
      };
    });

    //Escribir en el excel datos extraidos
    const wb = xlsx.utils.book_new();
    const ws = xlsx.utils.json_to_sheet(dataConDatosExtraidos);
    xlsx.utils.book_append_sheet(wb, ws, "Resultados");

    // Escribir el Excel a un buffer en lugar de guardarlo en disco
    const buffer = xlsx.write(wb, {
      bookType: "xlsx",
      type: "buffer",
      compression: true,
    });

    // Eliminar los archivos subido
    fs.unlinkSync(CSVDataPath);
    fs.unlinkSync(catalogPath);

    // Enviar el archivo como descarga
    res.setHeader("Content-Disposition", "attachment; filename=resultado.xlsx");
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    res.send(buffer);
  } catch (e) {
    res.status(500).json({ success: false, message: "Error procesando archivo: " + e, e });
  }
});

app.post("/upload/compare", upload.fields([{ name: "csv1" }, { name: "csv2" }]), async (req, res) => {
  const xlsx = require("xlsx");
  const fs = require("fs");
  const path = require("path");
  const csv = require("csv-parser");
  const multer = require("multer");
  const express = require("express");

  const upload = multer({ dest: "uploads/" });
  const app = express();

  // Función para leer CSV a JSON
  function readCSV(filePath) {
    return new Promise((resolve, reject) => {
      const results = [];
      fs.createReadStream(filePath)
        .pipe(csv())
        .on("data", (row) => results.push(row))
        .on("end", () => resolve(results))
        .on("error", (err) => reject(err));
    });
  }

  // CODIGO DESCARTADO FALTA OPTIMIZAR
  app.post("/upload/compare", upload.fields([{ name: "csv1" }, { name: "csv2" }]), async (req, res) => {
    try {
      const CSV1DataPath = req.files["csv1"][0].path;
      const CSV2DataPath = req.files["csv2"][0].path;

      const [dataCSV1, dataCSV2] = await Promise.all([readCSV(CSV1DataPath), readCSV(CSV2DataPath)]);

      // Convertimos las filas a string para comparar fácilmente
      const stringify = (row) => JSON.stringify(row);
      const setCSV2 = new Set(dataCSV2.map(stringify));

      const diferencias = dataCSV1.filter((row) => !setCSV2.has(stringify(row)));

      // Crear Excel con las diferencias
      const wb = xlsx.utils.book_new();
      const ws = xlsx.utils.json_to_sheet(diferencias);
      xlsx.utils.book_append_sheet(wb, ws, "Diferencias");

      const buffer = xlsx.write(wb, {
        bookType: "xlsx",
        type: "buffer",
        compression: true,
      });

      // Limpieza de archivos temporales
      fs.unlinkSync(CSV1DataPath);
      fs.unlinkSync(CSV2DataPath);

      res.setHeader("Content-Disposition", "attachment; filename=diferencias.xlsx");
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.send(buffer);
    } catch (err) {
      console.error("Error:", err);
      res.status(500).json({ error: "Ocurrió un error al procesar los archivos" });
    }
  });
});

app.listen(3000, () => {
  console.log("Servidor en http://localhost:3000");
});

app.listen(port, () => {
  console.log(`🚀 API corriendo en http://localhost:${port}`);
});
