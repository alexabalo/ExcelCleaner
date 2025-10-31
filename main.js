// Función para limpiar texto
function limpiarTexto(texto) {
  if (typeof texto !== "string") texto = String(texto ?? "");
  texto = texto.normalize("NFD").replace(/[\u0300-\u036f]/g, ""); // quita acentos
  texto = texto.replace(/[.,•·;:!?(){}\[\]"']/g, ""); // quita símbolos
  texto = texto.replace(/\s+/g, " ").trim(); // espacios dobles
  texto = texto.toUpperCase(); // a mayúsculas
  return texto;
}

// Función principal
document.getElementById("processBtn").addEventListener("click", async () => {
  const files = document.getElementById("fileInput").files;
  const resultDiv = document.getElementById("result");
  resultDiv.innerHTML = "";

  if (!files.length) {
    alert("Por favor, selecciona al menos un archivo Excel");
    return;
  }

  // 🔹 Recorre todos los archivos seleccionados
  for (const file of files) {
    const data = await file.arrayBuffer();
    const workbook = XLSX.read(data, { type: "array" });

    // 🔹 Crea un nuevo libro limpio
    const newWorkbook = XLSX.utils.book_new();

    // 🔹 Limpia cada hoja del archivo original
    workbook.SheetNames.forEach((sheetName) => {
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
      const cleaned = rows.map((row) =>
        row.map((cell) => limpiarTexto(cell))
      );
      const newSheet = XLSX.utils.aoa_to_sheet(cleaned);
      XLSX.utils.book_append_sheet(newWorkbook, newSheet, sheetName);
    });

    // 🔹 Guarda el archivo limpio UNA SOLA VEZ
    const cleanFileName = file.name.replace(/\.xlsx$/, "_LIMPIO.xlsx");
    XLSX.writeFile(newWorkbook, cleanFileName);

    // 🔹 Muestra mensaje de éxito
    const sheetCount = workbook.SheetNames.length;
    const msg = document.createElement("p");
    msg.innerHTML = `<b>${file.name}</b> fue limpiado y descargado como <b>${cleanFileName}</b> (${sheetCount} hojas procesadas)`;
    msg.classList.add("text-success");
    resultDiv.appendChild(msg);
  }

  // 🔹 Mensaje final
  const doneMsg = document.createElement("div");
  doneMsg.classList.add("alert", "alert-info", "mt-3");
  doneMsg.innerHTML = `<b>${files.length}</b> archivo(s) procesado(s) correctamente ✅`;
  resultDiv.appendChild(doneMsg);
});
