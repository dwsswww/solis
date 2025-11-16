// ============================================
// JS para tickets de salida con Excel completo
// ============================================

const inputExcel = document.getElementById('inputExcel');
const dniInput = document.getElementById('dni');
const nombreInput = document.getElementById('nombre');
const suggestionsBox = document.getElementById('suggestions');
const edadInput = document.getElementById('edad');
const aulaInput = document.getElementById('aula');
const gradoInput = document.getElementById('grado');
const seccionInput = document.getElementById('seccion');
const sexoInput = document.getElementById('sexo');
const fechaNacInput = document.getElementById('fecha_nac');
const agregarBtn = document.getElementById('agregar');
const tablaBody = document.querySelector('#tabla tbody');
const generarPdfBtn = document.getElementById('generarPdf');
const descripcionInput = document.getElementById('descripcion');

let estudiantes = [];

// Normalizar texto (para autocompletar)
function normalizar(str) {
    return String(str || '')
        .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
        .replace(/\s+/g, " ")
        .trim()
        .toLowerCase();
}

// ============================================
// 1) Cargar Excel
// ============================================
inputExcel.addEventListener("change", e => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = ev => {
        const data = new Uint8Array(ev.target.result);
        const workbook = XLSX.read(data, { type: "array" });

        const sheetName = workbook.SheetNames[0];
        const hoja = workbook.Sheets[sheetName];
        const json = XLSX.utils.sheet_to_json(hoja, { defval: "" });

        if (!json.length) return alert("El archivo está vacío.");

        // Mapear columnas automáticamente
        const columnas = Object.keys(json[0]);
        let mapa = {};
        columnas.forEach(col => mapa[normalizar(col)] = col);

        estudiantes = json.map(r => {
            const grado = r[mapa["grado"]] || "";
            const seccion = r[mapa["seccion"]] || r[mapa["sección"]] || "";

            return {
                dni: String(r[mapa["numero de documento"]] || "").trim(),
                ap_paterno: r[mapa["apellido paterno"]] || "",
                ap_materno: r[mapa["apellido materno"]] || "",
                nombres: r[mapa["nombres"]] || "",
                grado: grado,
                seccion: seccion,
                aula: `${grado} ${seccion}`.trim(),
                sexo: r[mapa["sexo"]] || "",
                fecha_nac: r[mapa["fecha de nacimiento"]] || "",
                edad: r[mapa["edad (al 31 de marzo)"]] || ""
            };
        });

        alert("✔ Archivo cargado correctamente");
    };

    reader.readAsArrayBuffer(file);
});

// ============================================
// 2) Autocompletar por nombre
// ============================================
nombreInput.addEventListener("input", () => {
    const term = normalizar(nombreInput.value);

    const resultados = term
        ? estudiantes.filter(s => {
            const full = `${s.ap_paterno} ${s.ap_materno} ${s.nombres}`.toLowerCase();
            return full.includes(term) || s.dni.includes(term);
        })
        : estudiantes;

    mostrarResultados(resultados);
});

function mostrarResultados(lista) {
    suggestionsBox.innerHTML = "";
    if (!lista.length) {
        suggestionsBox.style.display = "none";
        return;
    }

    suggestionsBox.style.display = "block";

    lista.slice(0, 10).forEach(s => {
        const div = document.createElement("div");
        div.className = "item";
        div.textContent = `${s.dni} - ${s.ap_paterno} ${s.ap_materno} ${s.nombres} - ${s.grado} ${s.seccion}`;
        div.onclick = () => seleccionarAlumno(s);
        suggestionsBox.appendChild(div);
    });
}

function seleccionarAlumno(s) {
    dniInput.value = s.dni;
    nombreInput.value = `${s.ap_paterno} ${s.ap_materno} ${s.nombres}`;
    gradoInput.value = s.grado;
    seccionInput.value = s.seccion;
    aulaInput.value = s.aula;
    sexoInput.value = s.sexo;
    fechaNacInput.value = s.fecha_nac;
    edadInput.value = s.edad;

    suggestionsBox.style.display = "none";
}

// ============================================
// 3) Buscar por DNI
// ============================================
dniInput.addEventListener("input", () => {
    const dni = dniInput.value.trim();
    const found = estudiantes.find(s => s.dni === dni);
    if (found) seleccionarAlumno(found);
});

// ============================================
// 4) Agregar estudiante a la tabla
// ============================================
agregarBtn.addEventListener("click", () => {
    const dni = dniInput.value || "N" + Math.floor(Math.random() * 900000 + 100000);
    const nombre = nombreInput.value.trim();
    const aula = aulaInput.value.trim();
    const edad = edadInput.value.trim();

    if (!nombre || !aula || !edad)
        return alert("Complete todos los campos antes de agregar.");

    const existe = Array.from(tablaBody.querySelectorAll("tr"))
        .some(tr => tr.children[0].textContent === dni);

    if (existe) return alert("Estudiante ya agregado.");

    const tr = document.createElement("tr");
    tr.innerHTML = `
        <td>${dni}</td>
        <td>${nombre}</td>
        <td>${aula}</td>
        <td>${edad}</td>
        <td><button class="btn-eliminar">Eliminar</button></td>
    `;
    tablaBody.appendChild(tr);

    limpiarInputs();
    alert("Estudiante agregado correctamente.");
});

// ============================================
// 5) Eliminar estudiante
// ============================================
tablaBody.addEventListener("click", e => {
    if (e.target.classList.contains("btn-eliminar")) {
        e.target.parentElement.parentElement.remove();
    }
});

// ============================================
// 6) Limpiar inputs
// ============================================
function limpiarInputs() {
    dniInput.value = "";
    nombreInput.value = "";
    gradoInput.value = "";
    seccionInput.value = "";
    aulaInput.value = "";
    edadInput.value = "";
    sexoInput.value = "";
    fechaNacInput.value = "";
}

// ============================================
// 7) Generar PDF (1 ticket por página)
// ============================================
generarPdfBtn.addEventListener("click", () => {
    const element = document.createElement('div');
    const rows = tablaBody.querySelectorAll("tr");

    rows.forEach(tr => {
        const cols = [...tr.querySelectorAll("td")];
        const texto = `
DNI: ${cols[0].innerText}
Nombre: ${cols[1].innerText}
Aula: ${cols[2].innerText}
Edad: ${cols[3].innerText}
Descripción: ${descripcionInput.value || "-"}
        `;

        const div = document.createElement('div');
        div.style.cssText = "page-break-after: always; white-space: pre-line;";
        div.textContent = texto;
        element.appendChild(div);
    });

    html2pdf()
        .set({
            margin: 10,
            filename: 'tickets.pdf',
            html2canvas: { scale: 2 },
            jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
        })
        .from(element)
        .save();
});
