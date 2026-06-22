document.addEventListener('DOMContentLoaded', () => {
    let estudiantes = [];
    let chartFicha = null;
    let chartGeneral = null;
    let estudianteActualId = null;

    // Escalabilidad de Secciones
    const seccionesPorGrado = {
        "1": ["A", "B", "C", "D"],
        "2": ["A", "B", "C"],
        "3": ["A", "B", "C"],
        "4": ["A", "B"],
        "5": ["A", "B"]
    };

    // Competencias Lectoras (6 Controles por competencia)
    const listaCompetencias = ["Comprensión Literal", "Comprensión Inferencial", "Comprensión Crítica", "Velocidad Lectora"];

    const cuerpoTabla = document.getElementById('tablaCuerpo');
    const vistaPrincipal = document.getElementById('vistaPrincipal');
    const vistaDirectorio = document.getElementById('vistaDirectorio');
    const vistaEstudiante = document.getElementById('vistaEstudiante');

    const selectGradoForm = document.getElementById('grado');
    const selectSeccionForm = document.getElementById('seccion');
    const selectGradoFiltro = document.getElementById('filtroGrado');
    const selectSeccionFiltro = document.getElementById('filtroSeccion');
    const selectCompetencia = document.getElementById('selectCompetencia');
    const filtroCompetenciaGrafico = document.getElementById('filtroCompetenciaGrafico');

    // Inicializar Reloj
    function actualizarReloj() {
        try {
            const ahora = new Date();
            const hora = ahora.getHours();
            let saludo = '¡Buenas noches!';
            if (hora >= 5 && hora < 12) saludo = '¡Buenos días!';
            else if (hora >= 12 && hora < 19) saludo = '¡Buenas tardes!';
            
            document.getElementById('saludoDinamico').innerHTML = `${saludo}, Bienvenido(a).`;
            const opcionesFecha = { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' };
            document.getElementById('fechaHora').textContent = ahora.toLocaleDateString('es-ES', opcionesFecha) + ' | ' + ahora.toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' });
        } catch (error) { console.error("Error reloj", error); }
    }
    actualizarReloj();
    setInterval(actualizarReloj, 1000);

    // Dropdowns Dinámicos
    function actualizarDropdownSecciones(gradoSeleccionado, elementoSelect, incluirOpcionTodos = false) {
        elementoSelect.innerHTML = ''; 
        if (incluirOpcionTodos) {
            elementoSelect.innerHTML += `<option value="todos">Todas las Secciones</option>`;
        } else if (!gradoSeleccionado || gradoSeleccionado === "todos") {
            elementoSelect.innerHTML += `<option value="" disabled selected>Seleccione grado</option>`;
            elementoSelect.disabled = true;
            return;
        }

        if (gradoSeleccionado && gradoSeleccionado !== "todos") {
            seccionesPorGrado[gradoSeleccionado].forEach(sec => {
                elementoSelect.innerHTML += `<option value="${sec}">Sección ${sec}</option>`;
            });
            elementoSelect.disabled = false;
        }
    }

    selectGradoForm.addEventListener('change', (e) => actualizarDropdownSecciones(e.target.value, selectSeccionForm, false));
    selectGradoFiltro.addEventListener('change', (e) => {
        actualizarDropdownSecciones(e.target.value, selectSeccionFiltro, true);
        filtrarYRenderizar(); 
    });

    // Navegación
    document.getElementById('btnIrDirectorio').addEventListener('click', () => {
        vistaPrincipal.classList.add('d-none');
        vistaDirectorio.classList.remove('d-none');
        filtrarYRenderizar();
    });
    document.getElementById('btnVolverPrincipal').addEventListener('click', () => {
        vistaDirectorio.classList.add('d-none');
        vistaPrincipal.classList.remove('d-none');
    });
    document.getElementById('btnRegresarDirectorio').addEventListener('click', () => {
        vistaEstudiante.classList.add('d-none');
        vistaDirectorio.classList.remove('d-none');
        filtrarYRenderizar();
    });

    // Crear estructura vacía de 6 controles por competencia
    function crearEstructuraNotas() {
        let compObj = {};
        listaCompetencias.forEach(comp => {
            compObj[comp] = {
                c1: { valor: null, fecha: null },
                c2: { valor: null, fecha: null },
                c3: { valor: null, fecha: null },
                c4: { valor: null, fecha: null },
                c5: { valor: null, fecha: null },
                c6: { valor: null, fecha: null }
            };
        });
        return compObj;
    }

    // Matricular Estudiante
    document.getElementById('formAlumno').addEventListener('submit', (e) => {
        e.preventDefault();
        const nuevo = {
            id: Date.now(),
            nombre: document.getElementById('nombre').value,
            apellido: document.getElementById('apellido').value,
            grado: document.getElementById('grado').value,
            seccion: document.getElementById('seccion').value,
            registro_comp: crearEstructuraNotas()
        };
        estudiantes.push(nuevo);
        e.target.reset();
        selectSeccionForm.innerHTML = `<option value="" disabled selected>Seleccione grado primero</option>`;
        selectSeccionForm.disabled = true;

        bootstrap.Modal.getInstance(document.getElementById('modalRegistro')).hide();
        filtrarYRenderizar();
        Swal.fire({ icon: 'success', title: '¡Matriculado!', text: 'El estudiante fue añadido al sistema.', timer: 1500, showConfirmButton: false });
    });

    // Cargar Excel Básico (Matrícula)
    document.getElementById('excelInput').addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = (evento) => {
            const data = new Uint8Array(evento.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const json = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);
            json.forEach(fila => {
                estudiantes.push({
                    id: Date.now() + Math.random(),
                    nombre: fila.Nombre || fila.Nombres || "S/N",
                    apellido: fila.Apellido || fila.Apellidos || "",
                    grado: String(fila.Grado || "1"),
                    seccion: String(fila.Seccion || fila.Sección || "A").toUpperCase(),
                    registro_comp: crearEstructuraNotas()
                });
            });
            document.getElementById('excelInput').value = '';
            bootstrap.Modal.getInstance(document.getElementById('modalExcel')).hide();
            filtrarYRenderizar();
            Swal.fire({ icon: 'success', title: 'Importación Exitosa', text: `Se matricularon ${json.length} estudiantes.`, confirmButtonColor: '#2A3B4C' });
        };
        reader.readAsArrayBuffer(file);
    });

    // Filtros y Render Tabla + Gráfico General
    function filtrarYRenderizar() {
        const g = selectGradoFiltro.value;
        const s = selectSeccionFiltro.value;
        const b = document.getElementById('buscador').value.toLowerCase();

        const filtrados = estudiantes.filter(est => {
            const cumpleGrado = (g === 'todos' || est.grado === g);
            const cumpleSeccion = (s === 'todos' || est.seccion === s);
            const cumpleBusqueda = (est.nombre + " " + est.apellido).toLowerCase().includes(b);
            return cumpleGrado && cumpleSeccion && cumpleBusqueda;
        });
        
        cuerpoTabla.innerHTML = '';
        if (filtrados.length === 0) {
            cuerpoTabla.innerHTML = `<tr><td colspan="4" class="text-center text-muted py-4">No se encontraron estudiantes en esta ubicación.</td></tr>`;
        } else {
            filtrados.forEach((est) => {
                const fila = document.createElement('tr');
                fila.innerHTML = `
                    <td>
                        <div class="fw-bold text-dark">${est.apellido}, ${est.nombre}</div>
                    </td>
                    <td><span class="badge bg-light text-dark border px-2 py-1">${est.grado}° Grado - Sec. "${est.seccion}"</span></td>
                    <td class="text-center">
                        <button class="btn btn-sm btn-primary rounded-pill px-3 shadow-sm btn-ver-ficha" data-id="${est.id}">
                            <i class="fas fa-id-card me-1"></i> Abrir Ficha
                        </button>
                    </td>
                    <td class="text-center">
                        <button class="btn btn-sm btn-light text-danger border border-light shadow-sm btn-eliminar" data-id="${est.id}">
                            <i class="fas fa-trash-alt"></i>
                        </button>
                    </td>
                `;
                cuerpoTabla.appendChild(fila);
            });

            document.querySelectorAll('.btn-ver-ficha').forEach(btn => btn.addEventListener('click', function() {
                abrirFichaEstudiante(parseFloat(this.getAttribute('data-id')));
            }));

            document.querySelectorAll('.btn-eliminar').forEach(btn => btn.addEventListener('click', function() {
                const id = parseFloat(this.getAttribute('data-id'));
                Swal.fire({
                    title: '¿Eliminar registro?', icon: 'warning', showCancelButton: true,
                    confirmButtonColor: '#dc3545', cancelButtonColor: '#6c757d', confirmButtonText: 'Sí, eliminar'
                }).then((result) => {
                    if (result.isConfirmed) {
                        estudiantes = estudiantes.filter(e => e.id !== id);
                        filtrarYRenderizar();
                    }
                });
            }));
        }

        renderGraficoGeneral(filtrados);
    }

    selectSeccionFiltro.addEventListener('change', filtrarYRenderizar);
    document.getElementById('buscador').addEventListener('input', filtrarYRenderizar);
    filtroCompetenciaGrafico.addEventListener('change', filtrarYRenderizar);

    // SISTEMATIZADOR GENERAL (GRÁFICO MACRO)
    function renderGraficoGeneral(listaFiltrada) {
        if (chartGeneral) chartGeneral.destroy();
        
        const compSelect = filtroCompetenciaGrafico.value;
        const sumas = { c1:0, c2:0, c3:0, c4:0, c5:0, c6:0 };
        const conteos = { c1:0, c2:0, c3:0, c4:0, c5:0, c6:0 };

        listaFiltrada.forEach(est => {
            const dataComp = est.registro_comp[compSelect];
            for(let i=1; i<=6; i++) {
                if(dataComp[`c${i}`].valor !== null) {
                    sumas[`c${i}`] += dataComp[`c${i}`].valor;
                    conteos[`c${i}`]++;
                }
            }
        });

        const promedios = [
            conteos.c1 > 0 ? (sumas.c1 / conteos.c1).toFixed(1) : 0,
            conteos.c2 > 0 ? (sumas.c2 / conteos.c2).toFixed(1) : 0,
            conteos.c3 > 0 ? (sumas.c3 / conteos.c3).toFixed(1) : 0,
            conteos.c4 > 0 ? (sumas.c4 / conteos.c4).toFixed(1) : 0,
            conteos.c5 > 0 ? (sumas.c5 / conteos.c5).toFixed(1) : 0,
            conteos.c6 > 0 ? (sumas.c6 / conteos.c6).toFixed(1) : 0
        ];

        const ctx = document.getElementById('graficoGeneral').getContext('2d');
        chartGeneral = new Chart(ctx, {
            type: 'line',
            data: {
                labels: ['Control 1', 'Control 2', 'Control 3', 'Control 4', 'Control 5', 'Control 6'],
                datasets: [{
                    label: 'Promedio del Grupo (0-20)',
                    data: promedios,
                    borderColor: '#0d6efd',
                    backgroundColor: 'rgba(13, 110, 253, 0.1)',
                    borderWidth: 3,
                    pointBackgroundColor: '#f1c40f',
                    pointRadius: 5,
                    fill: true,
                    tension: 0.3
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                scales: {
                    y: { beginAtZero: true, max: 20 },
                    x: { grid: { display: false } }
                },
                plugins: { legend: { display: false } }
            }
        });
    }

    /* --- LÓGICA DE LA FICHA INDIVIDUAL (6 CONTROLES) --- */
    function colorearInputNota(input) {
        input.classList.remove('text-success', 'text-danger');
        if (input.value !== "") {
            const val = parseFloat(input.value);
            if (val >= 11) input.classList.add('text-success');
            else input.classList.add('text-danger');
        }
    }

    for(let i=1; i<=6; i++) {
        document.getElementById(`notaC${i}`).addEventListener('input', function() { colorearInputNota(this); });
    }

    function abrirFichaEstudiante(id) {
        estudianteActualId = id;
        const est = estudiantes.find(e => e.id === id);
        if (!est) return;

        document.getElementById('fichaNombre').textContent = `${est.nombre} ${est.apellido}`;
        document.getElementById('fichaDetalleUbicacion').textContent = `${est.grado}° Año - Sección "${est.seccion}"`;
        
        cargarDatosCompetenciaFicha();

        vistaDirectorio.classList.add('d-none');
        vistaEstudiante.classList.remove('d-none');
    }

    selectCompetencia.addEventListener('change', cargarDatosCompetenciaFicha);

    function cargarDatosCompetenciaFicha() {
        const est = estudiantes.find(e => e.id === estudianteActualId);
        const compSel = selectCompetencia.value;
        const dataComp = est.registro_comp[compSel];

        for(let i=1; i<=6; i++) {
            const input = document.getElementById(`notaC${i}`);
            const fechaLabel = document.getElementById(`fechaC${i}`);
            const dataControl = dataComp[`c${i}`];

            if(dataControl.valor !== null) {
                input.value = dataControl.valor;
                fechaLabel.textContent = `${dataControl.fecha}`;
            } else {
                input.value = '';
                fechaLabel.textContent = "Sin registro";
            }
            colorearInputNota(input);
        }

        actualizarGraficoYMensaje(est.nombre, dataComp);
    }

    // Guardar Notas
    document.getElementById('btnActualizarNotas').addEventListener('click', () => {
        const est = estudiantes.find(e => e.id === estudianteActualId);
        const compSel = selectCompetencia.value;
        const fechaActual = new Date().toLocaleDateString('es-ES', {day: '2-digit', month: 'short', year: 'numeric'});

        for(let i=1; i<=6; i++) {
            const valInput = document.getElementById(`notaC${i}`).value;
            // Si el usuario ingresó un valor y NO había fecha registrada, le pone la de hoy
            // Si ya tenía fecha y la edita, mantiene la fecha de edición original para no falsear datos
            if(valInput !== "") {
                est.registro_comp[compSel][`c${i}`].valor = parseFloat(valInput);
                if(est.registro_comp[compSel][`c${i}`].fecha === null) {
                    est.registro_comp[compSel][`c${i}`].fecha = fechaActual;
                }
            } else {
                est.registro_comp[compSel][`c${i}`].valor = null;
                est.registro_comp[compSel][`c${i}`].fecha = null;
            }
        }

        cargarDatosCompetenciaFicha(); 
        Swal.fire({ icon: 'success', title: 'Progreso Guardado', text: `Controles de ${compSel} actualizados.`, timer: 1500, showConfirmButton: false });
    });

    // Calcular Mensaje de Progreso (Comparando siempre el último ingresado con el anterior)
    function actualizarGraficoYMensaje(nombreEstudiante, dataComp) {
        
        const notasGrafico = [
            dataComp.c1.valor, dataComp.c2.valor, dataComp.c3.valor, 
            dataComp.c4.valor, dataComp.c5.valor, dataComp.c6.valor
        ];

        const coloresBarras = notasGrafico.map(nota => {
            if (nota === null) return '#e9ecef';
            return nota >= 11 ? '#198754' : '#dc3545';
        });

        let controlesLlenos = [];
        for(let i=1; i<=6; i++) {
            if(dataComp[`c${i}`].valor !== null) {
                controlesLlenos.push(dataComp[`c${i}`].valor);
            }
        }

        let mensaje = "";
        let alertClass = "";

        if(controlesLlenos.length === 0) {
            mensaje = `<i class="fas fa-info-circle me-2"></i>Aún no hay controles registrados para esta competencia.`;
            alertClass = "alert-secondary text-secondary";
        } else if (controlesLlenos.length === 1) {
            mensaje = `<i class="fas fa-flag text-primary me-2"></i>Primer control añadido. Registra el segundo para ver la evolución.`;
            alertClass = "alert-primary text-primary";
        } else {
            const notaAnterior = controlesLlenos[controlesLlenos.length - 2];
            const notaActual = controlesLlenos[controlesLlenos.length - 1];

            if (notaActual > notaAnterior) {
                let pct = notaAnterior === 0 ? 100 : Math.round(((notaActual - notaAnterior) / Math.abs(notaAnterior)) * 100);
                mensaje = `<i class="fas fa-arrow-trend-up me-2"></i>${nombreEstudiante} subió su rendimiento en un ${pct}%.`;
                alertClass = "alert-success text-success";
            } else if (notaActual < notaAnterior) {
                let pct = Math.round(((notaAnterior - notaActual) / notaAnterior) * 100);
                mensaje = `<i class="fas fa-arrow-trend-down me-2"></i>${nombreEstudiante} bajó su rendimiento en un ${pct}%.`;
                alertClass = "alert-danger text-danger";
            } else {
                mensaje = `<i class="fas fa-equals me-2"></i>${nombreEstudiante} mantuvo exactamente su nivel (${notaActual}).`;
                alertClass = "alert-warning text-dark";
            }
        }

        // Se guarda el mensaje en el perfil del alumno para el reporte Excel general
        estudianteActualMensajeEvolutivo = mensaje.replace(/<[^>]*>?/gm, ''); // Quita tags HTML

        const msgDiv = document.getElementById('mensajeRendimiento');
        msgDiv.className = `alert ${alertClass} mb-4 fw-bold text-center border-0 shadow-sm bg-opacity-10`;
        msgDiv.innerHTML = mensaje;

        if (chartFicha) chartFicha.destroy();
        const ctx = document.getElementById('graficoFicha').getContext('2d');
        chartFicha = new Chart(ctx, {
            type: 'bar',
            data: {
                labels: ['C1', 'C2', 'C3', 'C4', 'C5', 'C6'],
                datasets: [{
                    label: 'Nota (0 - 20)',
                    data: notasGrafico,
                    backgroundColor: coloresBarras,
                    borderRadius: 4,
                    barPercentage: 0.6
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                scales: {
                    y: { beginAtZero: true, max: 20, grid: { borderDash: [2, 4] } },
                    x: { grid: { display: false } }
                },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: { label: function(context) { return context.raw === null ? ' Sin registro' : ' Nota: ' + context.raw; } }
                    }
                }
            }
        });
    }

    // Exportar Data
    document.getElementById('btnExportar').addEventListener('click', () => {
        if (estudiantes.length === 0) {
            Swal.fire({ icon: 'info', title: 'Directorio Vacío', text: 'No hay datos para exportar.' });
            return;
        }
        
        let datosExcel = [];

        estudiantes.forEach(e => {
            // Se asume que el reporte general quiere la info de "Comprensión Literal" como ejemplo. 
            // En un sistema avanzado se podría hacer una pestaña Excel por cada competencia.
            let compPrincipal = e.registro_comp["Comprensión Literal"];
            
            // Función auxiliar para determinar evolución en texto plano
            let evoText = "Sin datos";
            let cLlenos = [];
            for(let i=1; i<=6; i++) { if(compPrincipal[`c${i}`].valor !== null) cLlenos.push(compPrincipal[`c${i}`].valor); }
            if(cLlenos.length > 1) {
                let p = cLlenos[cLlenos.length - 2];
                let a = cLlenos[cLlenos.length - 1];
                if(a>p) evoText = `Mejoró ${p===0 ? 100 : Math.round(((a-p)/p)*100)}%`;
                else if(a<p) evoText = `Bajó ${Math.round(((p-a)/p)*100)}%`;
                else evoText = `Se mantuvo`;
            }

            datosExcel.push({
                "Apellidos": e.apellido, 
                "Nombres": e.nombre, 
                "Grado": e.grado + "° Sec", 
                "Sección": e.seccion,
                "Control 1": compPrincipal.c1.valor || "-",
                "Control 2": compPrincipal.c2.valor || "-",
                "Control 3": compPrincipal.c3.valor || "-",
                "Control 4": compPrincipal.c4.valor || "-",
                "Control 5": compPrincipal.c5.valor || "-",
                "Control 6": compPrincipal.c6.valor || "-",
                "Evolución (Comp. Literal)": evoText
            });
        });
        
        const ws = XLSX.utils.json_to_sheet(datosExcel);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Sistematizacion_PlanLector");
        XLSX.writeFile(wb, "Reporte_Sistematizado_PlanLector.xlsx");
    });
});