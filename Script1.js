document.addEventListener("DOMContentLoaded", function () {
    const studentForm = document.getElementById("studentForm");
    const seccionFormulario = document.getElementById("seccion-formulario");
    const seccionCarnet = document.getElementById("seccion-carnet");
    const seccionTabla = document.getElementById("seccion-tabla");
    const textosLaterales = document.getElementById("textos-laterales"); // Elemento de los textos

    const btnVerTabla = document.getElementById("btnVerTabla");
    const btnNuevoRegistro = document.getElementById("btnNuevoRegistro");
    const btnVolverFormulario = document.getElementById("btnVolverFormulario");
    const btnDescargarExcel = document.getElementById("btnDescargarExcel");
    const btnBorrarBD = document.getElementById("btnBorrarBD");
    const tablaCuerpo = document.getElementById("tablaCuerpo");

    let listaAlumnos = JSON.parse(localStorage.getItem("bd_alumnos_cetpro")) || [];

    function actualizarTabla() {
        tablaCuerpo.innerHTML = "";

        if (listaAlumnos.length === 0) {
            tablaCuerpo.innerHTML = `<tr><td colspan="7" style="text-align:center;">No hay alumnos registrados aún.</td></tr>`;
            return;
        }

        listaAlumnos.forEach((alumno, index) => {
            const fila = document.createElement("tr");
            fila.innerHTML = `
                <td>${index + 1}</td>
                <td>${alumno.Nombres}</td>
                <td>${alumno.Apellidos}</td>
                <td>${alumno.Edad}</td>
                <td>${alumno.Sexo}</td>
                <td>${alumno.Centro_Educativo}</td>
                <td>${alumno.Fecha_Registro}</td>
            `;
            tablaCuerpo.appendChild(fila);
        });
    }

    // Evento al registrar alumno
    studentForm.addEventListener("submit", function (e) {
        e.preventDefault();

        const nuevoAlumno = {
            Nombres: document.getElementById("nombres").value.trim(),
            Apellidos: document.getElementById("apellidos").value.trim(),
            Edad: document.getElementById("edad").value.trim(),
            Sexo: document.getElementById("sexo").value,
            Centro_Educativo: document.getElementById("centroEducativo").value.trim(),
            Fecha_Registro: new Date().toLocaleDateString() + " " + new Date().toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'})
        };

        listaAlumnos.push(nuevoAlumno);
        localStorage.setItem("bd_alumnos_cetpro", JSON.stringify(listaAlumnos));

        // Ocultar formulario Y OCULTAR TEXTOS LATERALES
        seccionFormulario.classList.add("hidden");
        textosLaterales.classList.add("hidden"); 
        
        // Mostrar carnet de verificación
        seccionCarnet.classList.remove("hidden");
    });

    // Navegación entre vistas del sistema
    btnVerTabla.addEventListener("click", function () {
        actualizarTabla();
        seccionCarnet.classList.add("hidden");
        textosLaterales.classList.add("hidden"); // Ocultar textos en la Base de Datos
        seccionTabla.classList.remove("hidden");
    });

    btnNuevoRegistro.addEventListener("click", function () {
        studentForm.reset();
        seccionCarnet.classList.add("hidden");
        seccionTabla.classList.add("hidden");
        
        // MOSTRAR nuevamente los textos al volver al formulario inicial
        textosLaterales.classList.remove("hidden"); 
        seccionFormulario.classList.remove("hidden");
    });

    btnVolverFormulario.addEventListener("click", function () {
        studentForm.reset();
        seccionTabla.classList.add("hidden");
        seccionCarnet.classList.add("hidden");
        
        // MOSTRAR nuevamente los textos al volver al formulario inicial
        textosLaterales.classList.remove("hidden"); 
        seccionFormulario.classList.remove("hidden");
    });

    // 📊 GENERACIÓN DE ARCHIVO EXCEL CON EXCELJS
    btnDescargarExcel.addEventListener("click", async function () {
        if (listaAlumnos.length === 0) {
            alert("No hay registros para exportar.");
            return;
        }

        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet("Alumnos Verificados");

        worksheet.mergeCells('A1:G1');
        const titleCell = worksheet.getCell('A1');
        titleCell.value = 'REPORTE OFICIAL DE ALUMNOS VERIFICADOS';
        titleCell.font = { name: 'Segoe UI', size: 15, bold: true, color: { argb: 'FFFFFF' } };
        titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '0F172A' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };

        worksheet.mergeCells('A2:G2');
        const subtitleCell = worksheet.getCell('A2');
        subtitleCell.value = 'CETPRO ARZ. OSCAR ARNULFO ROMERO - ANEXO TAMBORAPA PUEBLO';
        subtitleCell.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFF' } };
        subtitleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '0284C7' } };
        subtitleCell.alignment = { vertical: 'middle', horizontal: 'center' };

        worksheet.mergeCells('A3:G3');
        const infoCell = worksheet.getCell('A3');
        infoCell.value = `Docente a cargo: Alejandro Paul Araujo Mory | Reporte emitido el: ${new Date().toLocaleDateString()}`;
        infoCell.font = { name: 'Segoe UI', size: 10, italic: true, color: { argb: '475569' } };
        infoCell.alignment = { vertical: 'middle', horizontal: 'center' };

        worksheet.getRow(1).height = 30;
        worksheet.getRow(2).height = 22;
        worksheet.getRow(3).height = 20;

        const headers = ["N°", "Nombres", "Apellidos", "Edad", "Sexo", "Centro Educativo", "Fecha y Hora de Registro"];
        const headerRow = worksheet.getRow(5);
        headerRow.values = headers;
        headerRow.height = 26;

        headerRow.eachCell((cell) => {
            cell.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFF' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '0369A1' } };
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
            cell.border = {
                top: { style: 'medium', color: { argb: '0284C7' } },
                left: { style: 'thin', color: { argb: 'CBD5E1' } },
                bottom: { style: 'medium', color: { argb: '0284C7' } },
                right: { style: 'thin', color: { argb: 'CBD5E1' } }
            };
        });

        listaAlumnos.forEach((alumno, index) => {
            const rowIndex = 6 + index;
            const row = worksheet.getRow(rowIndex);

            row.values = [
                index + 1,
                alumno.Nombres,
                alumno.Apellidos,
                parseInt(alumno.Edad),
                alumno.Sexo,
                alumno.Centro_Educativo,
                alumno.Fecha_Registro
            ];
            row.height = 22;

            const isEven = index % 2 === 0;
            const rowBgColor = isEven ? 'F8FAFC' : 'FFFFFF';

            row.eachCell((cell, colNumber) => {
                cell.font = { name: 'Segoe UI', size: 10 };
                cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBgColor } };

                if (colNumber === 1 || colNumber === 4 || colNumber === 5 || colNumber === 7) {
                    cell.alignment = { vertical: 'middle', horizontal: 'center' };
                } else {
                    cell.alignment = { vertical: 'middle', horizontal: 'left' };
                }

                cell.border = {
                    top: { style: 'thin', color: { argb: 'E2E8F0' } },
                    left: { style: 'thin', color: { argb: 'E2E8F0' } },
                    bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
                    right: { style: 'thin', color: { argb: 'E2E8F0' } }
                };
            });
        });

        worksheet.columns = [
            { key: 'num', width: 8 },
            { key: 'nombres', width: 22 },
            { key: 'apellidos', width: 22 },
            { key: 'edad', width: 10 },
            { key: 'sexo', width: 14 },
            { key: 'centro', width: 40 },
            { key: 'fecha', width: 26 }
        ];

        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const link = document.createElement("a");
        link.href = URL.createObjectURL(blob);
        link.download = "Reporte_Alumnos_CETPRO_Tamborapa Pueblo.xlsx";
        link.click();
    });

    btnBorrarBD.addEventListener("click", function () {
        if (confirm("¿Estás seguro de borrar todos los registros acumulados?")) {
            localStorage.removeItem("bd_alumnos_cetpro");
            listaAlumnos = [];
            actualizarTabla();
        }
    });
});