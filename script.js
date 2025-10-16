function strToDate(hora) {
    const [hh, mm] = hora.split(":").map(Number);
    return new Date(0, 0, 0, hh, mm);
}

function dateToStr(date) {
    let hh = date.getHours().toString().padStart(2, '0');
    let mm = date.getMinutes().toString().padStart(2, '0');
    return `${hh}:${mm}`;
}

// Función para generar horarios al hacer clic
document.getElementById("generar").addEventListener("click", function() {
    // Tomar valores del formulario
    const apertura = document.getElementById("apertura").value;
    const cierre = document.getElementById("cierre").value;
    const numTurnos = parseInt(document.getElementById("numTurnos").value);
    const fechaInicioInput = document.getElementById("fechaInicio").value;
    const trabajadoresInput = document.getElementById("trabajadores").value;
    const trabajadoresFinSemanaInput = document.getElementById("trabajadoresFinSemana").value;

    // Validación básica
    if (!apertura || !cierre || !fechaInicioInput || !trabajadoresInput || numTurnos < 1) {
        alert("Por favor completa todos los campos correctamente.");
        return;
    }

    const fechaInicio = new Date(fechaInicioInput);
    const trabajadores = trabajadoresInput.split(",").map(t => t.trim()).filter(t => t);
    const trabajadoresFinSemana = trabajadoresFinSemanaInput.split(",").map(t => t.trim()).filter(t => t);

    // Calcular duración de turnos
    const horaApertura = strToDate(apertura);
    const horaCierre = strToDate(cierre);
    const horasTotal = (horaCierre - horaApertura) / 1000 / 3600;
    const duracionTurno = parseFloat((horasTotal / numTurnos).toFixed(2));

    // Inicializar estructuras
    let horarios = {};
    let horasPorPersona = {};
    trabajadores.forEach(t => { horarios[t] = {}; horasPorPersona[t] = 0; });

    // Generar semana
    for (let diaIdx = 0; diaIdx < 7; diaIdx++) {
        let fecha = new Date(fechaInicio);
        fecha.setDate(fecha.getDate() + diaIdx);
        let fechaStr = fecha.toLocaleDateString('es-ES');

        let turnosDia = [];
        for (let i = 0; i < numTurnos; i++) {
            let inicio = new Date(horaApertura.getTime() + i * duracionTurno * 3600 * 1000);
            let fin = new Date(horaApertura.getTime() + (i + 1) * duracionTurno * 3600 * 1000);
            if (i === numTurnos -1) fin = new Date(horaCierre.getTime());
            if (dateToStr(fin) === "23:59") fin.setMinutes(60);
            turnosDia.push([dateToStr(inicio), dateToStr(fin)]);
        }

        // Excluir trabajadores del fin de semana solo el lunes
        let disponibles = (diaIdx === 0) 
            ? trabajadores.filter(t => !trabajadoresFinSemana.includes(t)) 
            : [...trabajadores];

        // Ordenar por menos horas acumuladas
        let trabajadoresOrdenados = disponibles.sort((a,b) => horasPorPersona[a] - horasPorPersona[b]);
        let trabajadoresDia = turnosDia.map((_, idx) => trabajadoresOrdenados[idx % trabajadoresOrdenados.length]);

        trabajadores.forEach(trabajador => {
            let turnosAsignados = [];
            let horasTrabajadas = 0;
            turnosDia.forEach((t, idx) => {
                if (trabajadoresDia[idx] === trabajador) {
                    turnosAsignados.push(`${t[0]}-${t[1]}`);
                    horasTrabajadas += duracionTurno;
                }
            });
            let texto = turnosAsignados.join("\n");
            if (horasTrabajadas > 0) texto += `\n(${horasTrabajadas.toFixed(1)}h)`;
            horarios[trabajador][fechaStr] = texto;
            horasPorPersona[trabajador] += horasTrabajadas;
        });
    }

    // Añadir columna TOTAL
    trabajadores.forEach(t => horarios[t]["TOTAL"] = `${horasPorPersona[t].toFixed(1)}h`);

    // Mostrar tabla
    const fechas = Object.keys(horarios[trabajadores[0]]);
    const thead = document.getElementById("thead");
    const tbody = document.getElementById("tbody");

    // Limpiar tabla antes de rellenar
    thead.innerHTML = "";
    tbody.innerHTML = "";

    // Encabezado
    let trHead = "<tr><th>Trabajador</th>";
    fechas.forEach(f => trHead += `<th>${f}</th>`);
    trHead += "</tr>";
    thead.innerHTML = trHead;

    // Filas
    trabajadores.forEach(t => {
        let tr = `<tr><td>${t}</td>`;
        fechas.forEach(f => tr += `<td>${horarios[t][f]}</td>`);
        tr += "</tr>";
        tbody.innerHTML += tr;
    });

    // Mostrar botón de descarga
    const btnDescargar = document.getElementById("btnDescargar");
    btnDescargar.style.display = "inline-block";
btnDescargar.onclick = function() {
    const wb = XLSX.utils.book_new();
    const ws_data = [["Trabajador", ...fechas]];

    trabajadores.forEach(t => {
        // Convertimos los saltos de línea en celdas de Excel
        const fila = [t, ...fechas.map(f => horarios[t][f])];
        ws_data.push(fila);
    });

    const ws = XLSX.utils.aoa_to_sheet(ws_data);

    // Aplicar wrap text a todas las celdas
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let R = range.s.r; R <= range.e.r; ++R) {
        for (let C = range.s.c; C <= range.e.c; ++C) {
            const cell_address = {c:C, r:R};
            const cell_ref = XLSX.utils.encode_cell(cell_address);
            if(!ws[cell_ref]) continue;
            ws[cell_ref].s = { alignment: { wrapText: true } };
        }
    }

    XLSX.utils.book_append_sheet(wb, ws, "Horarios");
    XLSX.writeFile(wb, "horarios_bar.xlsx");
};

});
