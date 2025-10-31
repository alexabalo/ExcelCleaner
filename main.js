
// funcion para leer un archivo

function limpiarTexto(texto){
     if(typeof texto !== 'string') texto = String(texto ?? "");
     //elimina acentos(NFD, se encarga de descomponer el texto y sacarle los acentos
     texto = texto.normalize('NFD').replace(/[\u0300-\u036f]/g, "");
     //elimina comnas, puntos, viñetas y simbolos
     texto = texto.replace(/[.,•·;:!?(){}\[\]"']/g, "");
     //elimina dobles espacios
     texto = texto.replace(/\s+/g, " ").trim();
     //convertir a mayuscula
     texto = texto.toUpperCase();
     return texto;
}

//funcion principal

document.getElementById('processBtn').addEventListener('click', async()=> {
    const files = document.getElementById('fileInput').files;
    const resultDiv = document.getElementById('result');
    resultDiv.innerHTML = '';

    if(!files.lenght){
        alert('por favor, selecciona al menos un archivo Excel');
        return;
    }

    for(const file of files){
        const data = await file.arrayBuffer(); //arraybuffer transforma los datos de excel a datos binarios para que la computadora pueda leerlos
        const workbook = XLSX.read(data, {type: "array"});

        workbook.SheetNames.forEach(sheetName => {
            const sheet = workbook.Sheets[sheetName];
            const rows = XLSX.utils.sheet_to_json(sheet, {header: 1});
            const cleaned = rows.map(row => row.map(cell => limpiarTexto(cell)));

            const newSheet = XLSX.utils.aoa_to_sheet(cleaned);
            const newWorkBook = XLSX.utils.book_new();
            XLSX.utils.book_append_cheet(newWorkBook, newSheet, sheetName);

            const cleanFileName = file.name.replace(/\.xlsx$/, "_LIMPIO.xlsx");
            XLSX.writeFile(newWorkBook, cleanFileName);

            const msg = document.createElement('p');
            msg.innerHTML = ` <b>${file.name}</b> fue limpiado y descargado como <b>${cleanFileName}</b>`;
            msg.classList.add("text-success");
            resultDiv.appendChild(msg);
            
        });



    }






})