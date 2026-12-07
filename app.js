
/* =========================================================
   BP GRUPO RYS
   DASHBOARD FINANCIERO GERENCIAL
   ARCHIVO: app.js
   ========================================================= */

"use strict";


/* =========================================================
   01. CONFIGURACIÓN GENERAL
   ========================================================= */

const CONFIG = {

    archivoExcel: "./data/BALANCE DE PRUEBA EMPRESAS GRUPO RYS.xlsx",

    tarifaRenta: 0.35,

    registrosPorPagina: 25,

    moneda: "COP",

    idioma: "es-CO",

    incluirCostosProduccion: true,

    // Evita descontar dos veces el impuesto contabilizado.
    cuentasExcluirGastos: ["54"],

    // Cuenta considerada no deducible según la metodología.
    cuentaNoDeducible: "53",

    // AUTO: detecta la naturaleza predominante de cada clase.
    // 1: conserva el signo original.
    // -1: invierte el signo original.

    signos: {
        "1": "AUTO",
        "2": "AUTO",
        "3": "AUTO",
        "4": "AUTO",
        "5": "AUTO",
        "6": "AUTO",
        "7": "AUTO"
    },

    // Si la base gravable es negativa, el impuesto será cero.
    impuestoMinimoCero: true

};


const MESES = [

    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre"

];


const MESES_CORTOS = [

    "Ene", "Feb", "Mar", "Abr",
    "May", "Jun", "Jul", "Ago",
    "Sep", "Oct", "Nov", "Dic"

];


const COLORES = {

    ingresos: "#059669",
    costos: "#2563eb",
    gastos: "#ea580c",
    utilidad: "#047857",
    noDeducible: "#d97706",
    baseGravable: "#7c3aed",
    impuesto: "#dc2626",
    utilidadNeta: "#0d9488",
    activos: "#2563eb",
    pasivos: "#dc2626",
    patrimonio: "#059669"

};


/* =========================================================
   02. VARIABLES GLOBALES
   ========================================================= */

let datosOriginales = [];

let datosContables = [];

let registrosDetalle = [];
let encabezadosDetalle = [];
let filtrosDetalle = null;
let selectorEmpresasPrincipal;
let selectorEmpresasDetalle;

let empresasDisponibles = [];

let aniosDisponibles = [];

let paginaActual = 1;

let graficos = {};

let signosDetectados = {};

let advertencias = [];

let filtrosActuales = {

    empresas: [],

    informe: "ER",

    anio: null,

    mes: null,

    periodo: "ACUMULADO"

};


/* =========================================================
   03. FUNCIONES AUXILIARES
   ========================================================= */

function elemento(id) {

    return document.getElementById(id);

}


function escribir(id, valor) {

    const el = elemento(id);

    if (el) {

        el.textContent = valor;

    }

}


function mostrar(id, visible = true) {

    const el = elemento(id);

    if (el) {

        el.hidden = !visible;

    }

}


function normalizarTexto(valor) {

    return String(valor ?? "")

        .normalize("NFD")

        .replace(/[\u0300-\u036f]/g, "")

        .replace(/\u00A0/g, " ")

        .replace(/[^a-zA-Z0-9\s]/g, " ")

        .replace(/\s+/g, " ")

        .trim()

        .toUpperCase();

}


function textoLimpio(valor) {

    return String(valor ?? "")

        .replace(/\u00A0/g, " ")

        .replace(/\s+/g, " ")

        .trim();

}


function normalizarCuenta(valor) {

    return String(valor ?? "")

        .trim()

        .replace(/\.0+$/, "")

        .replace(/\D/g, "");

}


function escaparHTML(valor) {

    return String(valor ?? "")

        .replace(/&/g, "&amp;")

        .replace(/</g, "&lt;")

        .replace(/>/g, "&gt;")

        .replace(/"/g, "&quot;")

        .replace(/'/g, "&#039;");

}


function convertirNumero(valor) {

    if (typeof valor === "number") {

        return Number.isFinite(valor) ? valor : 0;

    }

    if (valor === null || valor === undefined || valor === "") {

        return 0;

    }

    let texto = String(valor)

        .trim()

        .replace(/COP/gi, "")

        .replace(/\$/g, "")

        .replace(/\s/g, "");

    if (/^\(.*\)$/.test(texto)) {

        texto = "-" + texto.slice(1, -1);

    }

    if (texto.includes(",") && texto.includes(".")) {

        if (texto.lastIndexOf(",") > texto.lastIndexOf(".")) {

            texto = texto.replace(/\./g, "").replace(",", ".");

        } else {

            texto = texto.replace(/,/g, "");

        }

    } else if (texto.includes(",")) {

        if (/^-?\d{1,3}(,\d{3})+$/.test(texto)) {

            texto = texto.replace(/,/g, "");

        } else {

            texto = texto.replace(",", ".");

        }

    } else if (/^-?\d{1,3}(\.\d{3})+$/.test(texto)) {

        texto = texto.replace(/\./g, "");

    }

    const numero = Number(texto);

    if (!Number.isFinite(numero)) {

        throw new Error("Valor financiero no válido: " + valor);

    }

    return numero;

}


function formatoMoneda(valor) {

    if (valor === null || valor === undefined) {

        return "—";

    }

    return new Intl.NumberFormat(CONFIG.idioma, {

        style: "currency",

        currency: CONFIG.moneda,

        maximumFractionDigits: 0,

        minimumFractionDigits: 0

    }).format(valor);

}


function formatoPorcentaje(valor) {

    if (valor === null || !Number.isFinite(valor)) {

        return "—";

    }

    return new Intl.NumberFormat(CONFIG.idioma, {

        minimumFractionDigits: 2,

        maximumFractionDigits: 2

    }).format(valor) + "%";

}


function dividirSeguro(numerador, denominador) {

    if (denominador === 0) {

        return null;

    }

    return (numerador / denominador) * 100;

}


function sumar(registros, campo) {

    return registros.reduce(

        (total, registro) => total + (registro[campo] || 0),

        0

    );

}


function claseValor(valor) {

    if (valor === null || valor === undefined) {

        return "";

    }

    if (valor < 0) return "valor-negativo";

    if (valor > 0) return "valor-positivo";

    return "valor-cero";

}


function actualizarIndicador(id, valor, colorear = false) {

    const el = elemento(id);

    if (!el) return;

    el.textContent = formatoMoneda(valor);

    el.classList.remove(

        "valor-positivo",

        "valor-negativo",

        "valor-cero"

    );

    if (colorear && valor !== null) {

        el.classList.add(claseValor(valor));

    }

}


function valorDisponible(valor) {

    return valor !== null &&

        valor !== undefined &&

        textoLimpio(valor) !== "";

}


/* =========================================================
   04. RECONOCIMIENTO DE COLUMNAS DEL EXCEL
   ========================================================= */

const COLUMNAS = {

    empresa: [

        "EMPRESA",
        "COMPANIA",
        "NOMBRE EMPRESA",
        "RAZON SOCIAL",
        "SOCIEDAD",
        "GRUPO EMPRESARIAL"

    ],

    informe: [

        "TIPO DE INFORME",
        "TIPO INFORME",
        "INFORME",
        "TIPO FINANCIERO",
        "ESTADO FINANCIERO",
        "TIPO DE FINANCIERO",
        "TIPO"

    ],

    cuenta: [

        "CUENTA",
        "CODIGO",
        "CODIGO CUENTA",
        "CODIGO CONTABLE",
        "CUENTA CONTABLE",
        "COD CUENTA",
        "CODIGO DE CUENTA"

    ],

    nombreCuenta: [

        "NOMBRE CUENTA",
        "NOMBRE DE LA CUENTA",
        "DESCRIPCION CUENTA",
        "DESCRIPCION",
        "DETALLE CUENTA",
        "NOMBRE CONTABLE"

    ],

    nit: [

        "NIT",
        "NIT TERCERO",
        "IDENTIFICACION",
        "DOCUMENTO TERCERO",
        "IDENTIFICACION TERCERO"

    ],

    tercero: [

        "TERCERO",
        "NOMBRE TERCERO",
        "NOMBRE DEL TERCERO",
        "RAZON SOCIAL TERCERO",
        "BENEFICIARIO"

    ],

    anio: [

        "ANO",
        "ANIO",
        "YEAR",
        "VIGENCIA"

    ],

    mes: [

        "MES",
        "MONTH",
        "MES CORTE",
        "MES DE CORTE"

    ],

    periodo: [

        "PERIODO",
        "FECHA",
        "FECHA CORTE",
        "FECHA DE CORTE",
        "CORTE"

    ],

    movimiento: [

        "MOVIMIENTO MES A MES",
        "MOVIMIENTOS MES A MES",
        "MOVIMIENTO MENSUAL",
        "MOVIMIENTO DEL MES",
        "MOVIMIENTO MES",
        "MOVIMIENTO"

    ],

    saldo: [

        "NUEVO SALDO",
        "SALDO FINAL",
        "SALDO NUEVO",
        "SALDO AL CORTE"

    ]

};


function obtenerColumna(encabezados, alternativas) {

    const normalizados = encabezados.map(normalizarTexto);

    for (const alternativa of alternativas) {

        const indice = normalizados.indexOf(

            normalizarTexto(alternativa)

        );

        if (indice !== -1) {

            return indice;

        }

    }

    return -1;

}


function mapearColumnas(encabezados) {

    const resultado = {};

    Object.entries(COLUMNAS).forEach(([campo, alternativas]) => {

        resultado[campo] = obtenerColumna(

            encabezados,

            alternativas

        );

    });

    return resultado;

}


function buscarFilaEncabezados(filas) {

    const limite = Math.min(filas.length, 30);

    for (let i = 0; i < limite; i++) {

        const mapa = mapearColumnas(filas[i] || []);

        const tieneCuenta = mapa.cuenta >= 0;

        const tieneValor =

            mapa.movimiento >= 0 || mapa.saldo >= 0;

        if (tieneCuenta && tieneValor) {

            return {

                indice: i,

                mapa

            };

        }

    }

    return null;

}


function leerCelda(fila, indice) {

    if (indice === -1 || indice === undefined) {

        return "";

    }

    return fila[indice] ?? "";

}


/* =========================================================
   05. RECONOCIMIENTO DE PERIODOS
   ========================================================= */

function interpretarMes(valor) {

    if (!valorDisponible(valor)) return null;

    if (typeof valor === "number") {

        if (Number.isInteger(valor) && valor >= 1 && valor <= 12) {

            return valor;

        }

    }

    const texto = normalizarTexto(valor);

    if (/^\d{1,2}$/.test(texto)) {

        const numero = Number(texto);

        return numero >= 1 && numero <= 12 ? numero : null;

    }

    const mesesAlternativos = {

        ENE: 1,
        ENERO: 1,
        JAN: 1,

        FEB: 2,
        FEBRERO: 2,

        MAR: 3,
        MARZO: 3,

        ABR: 4,
        ABRIL: 4,
        APR: 4,

        MAY: 5,
        MAYO: 5,

        JUN: 6,
        JUNIO: 6,

        JUL: 7,
        JULIO: 7,

        AGO: 8,
        AGOSTO: 8,
        AUG: 8,

        SEP: 9,
        SEPT: 9,
        SET: 9,
        SEPTIEMBRE: 9,
        SETIEMBRE: 9,

        OCT: 10,
        OCTUBRE: 10,

        NOV: 11,
        NOVIEMBRE: 11,

        DIC: 12,
        DICIEMBRE: 12,
        DEC: 12

    };

    const palabras = texto.split(" ");

    for (const palabra of palabras) {

        if (mesesAlternativos[palabra]) {

            return mesesAlternativos[palabra];

        }

    }

    return null;

}


function interpretarAnio(valor) {

    const texto = String(valor ?? "");

    const coincidencia = texto.match(/\b(19\d{2}|20\d{2})\b/);

    return coincidencia ? Number(coincidencia[0]) : null;

}


function interpretarFecha(valor) {

    if (!valorDisponible(valor)) {

        return {};

    }

    if (valor instanceof Date && !isNaN(valor.getTime())) {

        return {

            anio: valor.getFullYear(),

            mes: valor.getMonth() + 1

        };

    }

    if (

        typeof valor === "number" &&

        valor > 20000 &&

        valor < 100000

    ) {

        const fecha = XLSX.SSF.parse_date_code(valor);

        if (fecha) {

            return {

                anio: fecha.y,

                mes: fecha.m

            };

        }

    }

    const texto = textoLimpio(valor);

    // Formato YYYY-MM o YYYY-MM-DD.

    let coincidencia = texto.match(

        /^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?$/

    );

    if (coincidencia) {

        return {

            anio: Number(coincidencia[1]),

            mes: Number(coincidencia[2])

        };

    }

    // Formato DD/MM/YYYY.

    coincidencia = texto.match(

        /^\d{1,2}[-/](\d{1,2})[-/](\d{4})$/

    );

    if (coincidencia) {

        return {

            anio: Number(coincidencia[2]),

            mes: Number(coincidencia[1])

        };

    }

    // Formato MM/YYYY.

    coincidencia = texto.match(

        /^(\d{1,2})[-/](\d{4})$/

    );

    if (coincidencia) {

        return {

            anio: Number(coincidencia[2]),

            mes: Number(coincidencia[1])

        };

    }

    // Formato YYYYMM.

    coincidencia = texto.match(/^(\d{4})(\d{2})$/);

    if (coincidencia) {

        return {

            anio: Number(coincidencia[1]),

            mes: Number(coincidencia[2])

        };

    }

    // Formato "Agosto 2026".

    return {

        anio: interpretarAnio(texto),

        mes: interpretarMes(texto)

    };

}


function identificarInforme(valor, cuenta) {

    const texto = normalizarTexto(valor);

    if (

        texto === "ER" ||

        texto.includes("ESTADO DE RESULTADOS") ||

        texto.includes("ESTADO RESULTADOS") ||

        texto.includes("PERDIDAS Y GANANCIAS") ||

        texto.includes("RESULTADOS")

    ) {

        return "ER";

    }

    if (

        texto === "EF" ||

        texto.includes("ESTADO FINANCIERO") ||

        texto.includes("ESTADO DE SITUACION FINANCIERA") ||

        texto.includes("BALANCE GENERAL")

    ) {

        return "EF";

    }

    // Si no existe el informe, se clasifica por cuenta.

    if (!texto) {

        if (["1", "2", "3"].includes(cuenta.charAt(0))) {

            return "EF";

        }

        if (["4", "5", "6", "7"].includes(cuenta.charAt(0))) {

            return "ER";

        }

    }

    return null;

}


/* =========================================================
   06. CARGA DEL ARCHIVO EXCEL
   ========================================================= */

async function cargarExcel() {

    mostrar("loadingContainer", true);

    mostrar("errorContainer", false);

    advertencias = [];

    const boton = elemento("btnActualizar");

    if (boton) boton.disabled = true;

    try {

        if (typeof XLSX === "undefined") {

            throw new Error(

                "No se pudo cargar la librería SheetJS."

            );

        }

        if (typeof Chart === "undefined") {

            throw new Error(

                "No se pudo cargar la librería Chart.js."

            );

        }

        const respuesta = await fetch(

            CONFIG.archivoExcel,

            {

                cache: "no-store"

            }

        );

        if (!respuesta.ok) {

            throw new Error(

                "No se encontró el archivo Excel: " +

                CONFIG.archivoExcel +

                ". Código HTTP: " + respuesta.status

            );

        }

        const buffer = await respuesta.arrayBuffer();

        const libro = XLSX.read(buffer, {

            type: "array",

            cellDates: true

        });

        datosOriginales = procesarLibro(libro);

        if (datosOriginales.length === 0) {

            throw new Error(

                "No se encontraron registros financieros válidos. " +

                "Verifica los encabezados, empresas, cuentas y periodos."

            );

        }

        datosContables = eliminarDuplicidadJerarquica(

            datosOriginales

        );

        detectarSignosContables();

        prepararFiltros();

        actualizarDashboard();
        actualizarDetalleCuentas();

        escribir(

            "ultimaActualizacion",

            new Date().toLocaleString("es-CO")

        );

        console.info(

            "Registros originales:",

            datosOriginales.length

        );

        console.info(

            "Registros utilizados para indicadores:",

            datosContables.length

        );

        console.info(

            "Signos contables detectados:",

            signosDetectados

        );

        if (advertencias.length) {

            console.warn("Advertencias:", advertencias);

            escribir(

                "errorMessage",

                advertencias.slice(0, 5).join(" | ") +

                (advertencias.length > 5

                    ? " | Consulta la consola para ver más detalles."

                    : "")

            );

            mostrar("errorContainer", true);

        }

    } catch (error) {

        console.error(error);

        mostrar("errorContainer", true);

        escribir("errorMessage", error.message);

    } finally {

        mostrar("loadingContainer", false);

        if (boton) boton.disabled = false;

    }

}


/* =========================================================
   07. PROCESAMIENTO DE LAS HOJAS
   ========================================================= */

function procesarLibro(libro) {

    const registros = [];

    const nombresEmpresas = new Map();

    let filasOmitidas = 0;

    libro.SheetNames.forEach(nombreHoja => {

        const hoja = libro.Sheets[nombreHoja];

        const filas = XLSX.utils.sheet_to_json(hoja, {

            header: 1,

            defval: "",

            raw: true,

            blankrows: false

        });

        if (!filas.length) return;

        const encabezado = buscarFilaEncabezados(filas);

        if (!encabezado) {

            console.warn(

                "Hoja omitida por falta de encabezados:",

                nombreHoja

            );

            return;

        }

        const mapa = encabezado.mapa;

        console.info(

            "Columnas detectadas en " + nombreHoja,

            mapa

        );

        const periodoHoja = interpretarFecha(nombreHoja);

        for (

            let i = encabezado.indice + 1;

            i < filas.length;

            i++

        ) {

            const fila = filas[i];

            const cuenta = normalizarCuenta(

                leerCelda(fila, mapa.cuenta)

            );

            if (!cuenta) continue;

            const clase = cuenta.charAt(0);

            if (!["1", "2", "3", "4", "5", "6", "7"].includes(clase)) {

                continue;

            }

            let empresa = textoLimpio(

                leerCelda(fila, mapa.empresa)

            );

            // Si no existe columna empresa, usa el nombre
            // de la hoja únicamente cuando no sea un periodo.

            if (!empresa && mapa.empresa === -1) {

                if (!periodoHoja.mes && !periodoHoja.anio) {

                    empresa = nombreHoja;

                }

            }

            if (!empresa) {

                filasOmitidas++;

                continue;

            }

            const claveEmpresa = normalizarTexto(empresa);

            if (!nombresEmpresas.has(claveEmpresa)) {

                nombresEmpresas.set(claveEmpresa, empresa);

            }

            empresa = nombresEmpresas.get(claveEmpresa);

            const informe = identificarInforme(

                leerCelda(fila, mapa.informe),

                cuenta

            );

            if (!informe) {

                filasOmitidas++;

                continue;

            }

            const periodo = interpretarFecha(

                leerCelda(fila, mapa.periodo)

            );

            const valorMes = leerCelda(fila, mapa.mes);
            const fechaMes = interpretarFecha(valorMes);

            const anio =

                interpretarAnio(leerCelda(fila, mapa.anio)) ||

                periodo.anio ||

                fechaMes.anio ||
                interpretarAnio(valorMes) ||

                periodoHoja.anio;

            const mes =

                fechaMes.mes ||
                interpretarMes(valorMes) ||

                periodo.mes ||

                periodoHoja.mes;

            if (!anio || !mes || mes < 1 || mes > 12) {

                filasOmitidas++;

                continue;

            }

            const valorMovimiento = leerCelda(

                fila,

                mapa.movimiento

            );

            const valorSaldo = leerCelda(

                fila,

                mapa.saldo

            );

            // ER: exclusivamente movimiento mes a mes.
            // EF: exclusivamente nuevo saldo.

            const valorOrigen = informe === "ER"

                ? valorMovimiento

                : valorSaldo;

            if (!valorDisponible(valorOrigen)) {

                filasOmitidas++;

                continue;

            }

            const valor = convertirNumero(valorOrigen);

            registros.push({

                empresa,

                informe,

                cuenta,

                clase,

                nombreCuenta: textoLimpio(

                    leerCelda(fila, mapa.nombreCuenta)

                ),

                nit: textoLimpio(

                    leerCelda(fila, mapa.nit)

                ),

                tercero: textoLimpio(

                    leerCelda(fila, mapa.tercero)

                ),

                anio,

                mes,

                movimiento: informe === "ER" ? valor : null,

                saldo: informe === "EF" ? valor : null,

                valor,

                hoja: nombreHoja

            });

        }

    });

    if (filasOmitidas > 0) {

        advertencias.push(

            filasOmitidas +

            " filas omitidas por falta de empresa, periodo, informe o valor."

        );

    }

    return registros;

}


/* =========================================================
   08. PREVENCIÓN DE DUPLICIDAD CONTABLE
   ========================================================= */

function eliminarDuplicidadJerarquica(registros) {

    const grupos = new Map();

    registros.forEach(registro => {

        const clave = JSON.stringify([

            registro.empresa,

            registro.informe,

            registro.anio,

            registro.mes

        ]);

        if (!grupos.has(clave)) {

            grupos.set(clave, []);

        }

        grupos.get(clave).push(registro);

    });

    const resultado = [];

    grupos.forEach(grupo => {

        const porCuenta = new Map();

        grupo.forEach(registro => {

            if (!porCuenta.has(registro.cuenta)) {

                porCuenta.set(registro.cuenta, []);

            }

            porCuenta.get(registro.cuenta).push(registro);

        });

        const cuentas = [...porCuenta.keys()].sort();

        cuentas.forEach((cuenta, indice) => {

            const siguiente = cuentas[indice + 1];

            // Si existe una cuenta hija, no sumar su padre.

            const tieneDescendientes = siguiente &&

                siguiente.length > cuenta.length &&

                siguiente.startsWith(cuenta);

            if (tieneDescendientes) return;

            const filasCuenta = porCuenta.get(cuenta);

            const filasSinTercero = filasCuenta.filter(

                fila => !fila.nit && !fila.tercero

            );

            const filasConTercero = filasCuenta.filter(

                fila => fila.nit || fila.tercero

            );

            // Si existe resumen de cuenta y desglose por tercero,
            // usa el desglose sin sumar nuevamente el resumen.

            const filasValidas = filasConTercero.length

                ? filasConTercero

                : filasSinTercero;

            resultado.push(...filasValidas);

        });

    });

    return resultado;

}


/* =========================================================
   09. NATURALEZA DE LOS SIGNOS CONTABLES
   ========================================================= */

function detectarSignosContables() {

    signosDetectados = {};

    const grupos = new Map();

    datosContables.forEach(registro => {

        const clave = JSON.stringify([

            registro.empresa,

            registro.clase

        ]);

        grupos.set(

            clave,

            (grupos.get(clave) || 0) + registro.valor

        );

    });

    grupos.forEach((total, clave) => {

        const [, clase] = JSON.parse(clave);

        const configurado = CONFIG.signos[clase];

        if (configurado === 1 || configurado === -1) {

            signosDetectados[clave] = configurado;

        } else {

            signosDetectados[clave] = total < 0 ? -1 : 1;

        }

    });

}


function valorFinanciero(registro) {

    const clave = JSON.stringify([

        registro.empresa,

        registro.clase

    ]);

    const signo = signosDetectados[clave] || 1;

    return registro.valor * signo;

}


/* =========================================================
   10. CONFIGURACIÓN DE FILTROS
   ========================================================= */

function llenarSelect(id, opciones, valorSeleccionado) {

    const select = elemento(id);

    if (!select) return;

    select.replaceChildren();

    opciones.forEach(opcion => {

        const item = document.createElement("option");

        item.value = opcion.valor;

        item.textContent = opcion.texto;

        select.appendChild(item);

    });

    if (

        [...select.options].some(

            opcion => opcion.value === String(valorSeleccionado)

        )

    ) {

        select.value = String(valorSeleccionado);

    }

}


function crearSelectorEmpresas(id, alAplicar) {
    const control = elemento(id);
    control.append(elemento("plantillaEmpresaMultiselect").content.cloneNode(true));
    const resumen = control.querySelector("[data-resumen]");
    const buscador = control.querySelector("input[type=search]");
    const lista = control.querySelector("[data-opciones]");
    const sinCoincidencias = control.querySelector("[data-sin-coincidencias]");
    const todas = control.querySelector("[data-todas]");
    const cantidad = control.querySelector("[data-cantidad]");
    const disparador = control.querySelector("summary");
    let opciones = [];
    let seleccion = null;
    let borrador = new Set();
    let casillas = [];

    function actualizarEstado() {
        const total = borrador.size;
        todas.checked = opciones.length > 0 && total === opciones.length;
        todas.indeterminate = total > 0 && total < opciones.length;
        todas.disabled = !opciones.length;
        cantidad.textContent = total === 1 ? "1 seleccionada" : total + " seleccionadas";
        for (const { casilla } of casillas) casilla.checked = borrador.has(casilla.value);
    }

    function filtrarOpciones() {
        const consulta = normalizarTexto(buscador.value);
        let visibles = 0;
        for (const { etiqueta, nombre } of casillas) {
            etiqueta.hidden = !nombre.includes(consulta);
            if (!etiqueta.hidden) visibles++;
        }
        sinCoincidencias.hidden = visibles > 0;
    }

    function seleccionar(empresas) {
        const elegidas = new Set(empresas);
        seleccion = opciones.filter(empresa => elegidas.has(empresa));
        borrador = new Set(seleccion);
        resumen.textContent = seleccion.length === 0 ? "Seleccionar empresas"
            : seleccion.length === opciones.length ? "Todas las empresas"
            : seleccion.length === 1 ? seleccion[0]
            : seleccion.length + " empresas seleccionadas";
        disparador.setAttribute("aria-label", "Empresa: " + resumen.textContent);
        actualizarEstado();
    }

    function cargarOpciones(empresas) {
        opciones = [...empresas];
        casillas = opciones.map(empresa => {
            const etiqueta = document.createElement("label");
            etiqueta.className = "empresa-casilla";
            const casilla = document.createElement("input");
            casilla.type = "checkbox";
            casilla.value = empresa;
            etiqueta.append(casilla, document.createTextNode(empresa));
            casilla.addEventListener("change", () => {
                if (casilla.checked) borrador.add(empresa);
                else borrador.delete(empresa);
                actualizarEstado();
            });
            return { etiqueta, casilla, nombre: normalizarTexto(empresa) };
        });
        lista.replaceChildren(...casillas.map(({ etiqueta }) => etiqueta));
        seleccionar(seleccion ?? opciones);
        filtrarOpciones();
    }

    control.addEventListener("toggle", () => {
        if (!control.open) return;
        borrador = new Set(seleccion ?? []);
        buscador.value = "";
        actualizarEstado();
        filtrarOpciones();
        buscador.focus();
    });
    buscador.addEventListener("input", filtrarOpciones);
    todas.addEventListener("change", () => {
        borrador = new Set(todas.checked ? opciones : []);
        actualizarEstado();
    });
    control.querySelector("[data-limpiar]").addEventListener("click", () => {
        borrador.clear();
        actualizarEstado();
    });
    control.querySelector("[data-aplicar]").addEventListener("click", () => {
        seleccionar(borrador);
        control.open = false;
        disparador.focus();
        alAplicar();
    });
    control.addEventListener("keydown", evento => {
        if (evento.key !== "Escape" || !control.open) return;
        control.open = false;
        disparador.focus();
    });
    document.addEventListener("click", evento => {
        if (control.open && !control.contains(evento.target)) control.open = false;
    });

    return { cargarOpciones, seleccionar, obtener: () => [...(seleccion ?? [])] };
}


function prepararFiltros() {

    empresasDisponibles = [

        ...new Set(datosOriginales.map(d => d.empresa))

    ].sort((a, b) => a.localeCompare(b, "es"));

    aniosDisponibles = [

        ...new Set(datosOriginales.map(d => d.anio))

    ].sort((a, b) => b - a);

    selectorEmpresasPrincipal.cargarOpciones(empresasDisponibles);
    selectorEmpresasDetalle.cargarOpciones(empresasDisponibles);

    const anioAnterior = elemento("filtroAnio")?.value;

    llenarSelect(

        "filtroAnio",

        aniosDisponibles.map(anio => ({

            valor: anio,

            texto: anio

        })),

        anioAnterior || aniosDisponibles[0]

    );

    actualizarFiltroMes();

}


function actualizarFiltrosPrincipales() {
    actualizarFiltroMes();
    actualizarDashboard();
}


function obtenerUltimoMes(anio, informe, empresas) {

    const meses = datosOriginales

        .filter(d =>

            d.anio === anio &&

            d.informe === informe &&

            empresas.includes(d.empresa)

        )

        .map(d => d.mes);

    return meses.length ? Math.max(...meses) : null;

}


function actualizarFiltroMes() {

    const anio = Number(elemento("filtroAnio")?.value);

    const informe = elemento("filtroInforme")?.value || "ER";

    const empresas = selectorEmpresasPrincipal.obtener();

    const mesAnterior = elemento("filtroMes")?.value;

    const meses = [

        ...new Set(

            datosOriginales

                .filter(d =>

                    d.anio === anio &&

                    d.informe === informe &&

                    empresas.includes(d.empresa)

                )

                .map(d => d.mes)

        )

    ].sort((a, b) => a - b);

    llenarSelect(

        "filtroMes",

        [

            {

                valor: "ULTIMO",

                texto: "Último corte disponible"

            },

            ...meses.map(mes => ({

                valor: mes,

                texto: MESES[mes - 1]

            }))

        ],

        mesAnterior || "ULTIMO"

    );

}


function leerFiltros() {

    const informe = elemento("filtroInforme")?.value || "ER";

    const anio = Number(elemento("filtroAnio")?.value);

    const mesSeleccionado = elemento("filtroMes")?.value || "ULTIMO";

    const periodo = elemento("filtroPeriodo")?.value || "ACUMULADO";

    const empresas = selectorEmpresasPrincipal.obtener();

    const ultimoMes = obtenerUltimoMes(

        anio,

        informe,

        empresas

    );

    const mes = mesSeleccionado === "ULTIMO"

        ? ultimoMes

        : Number(mesSeleccionado);

    filtrosActuales = {

        empresas,

        informe,

        anio,

        mes,

        periodo: informe === "EF" ? "MENSUAL" : periodo

    };

    return filtrosActuales;

}


/* =========================================================
   11. FILTRADO DE INFORMACIÓN CONTABLE
   ========================================================= */

function filtrarRegistros({

    empresas,

    informe = "ER",

    anio,

    mes,

    periodo = "ACUMULADO",

    origen = datosContables

}) {

    if (!mes || !anio) return [];

    return origen.filter(registro => {

        if (registro.informe !== informe) return false;

        if (registro.anio !== anio) return false;

        if (!empresas.includes(registro.empresa)) return false;

        // EF nunca acumula saldos mensuales.

        if (informe === "EF" || periodo === "MENSUAL") {

            return registro.mes === mes;

        }

        return registro.mes <= mes;

    });

}


/* =========================================================
   12. CÁLCULO FINANCIERO DEL ESTADO DE RESULTADOS
   ========================================================= */

function calcularImpuestoRenta(baseGravable) {

    const impuesto = baseGravable * CONFIG.tarifaRenta;

    return CONFIG.impuestoMinimoCero

        ? Math.max(0, impuesto)

        : impuesto;

}


function calcularER(registros) {

    let ingresos = 0;

    let costos = 0;

    let gastos = 0;

    let gastoNoDeducible = 0;

    let impuestoContabilizado = 0;

    registros.forEach(registro => {

        const cuenta = registro.cuenta;

        const valor = valorFinanciero(registro);

        if (cuenta.startsWith("4")) {

            ingresos += valor;

        }

        if (

            cuenta.startsWith("6") ||

            (

                CONFIG.incluirCostosProduccion &&

                cuenta.startsWith("7")

            )

        ) {

            costos += valor;

        }

        if (cuenta.startsWith("5")) {

            const excluir = CONFIG.cuentasExcluirGastos.some(

                prefijo => cuenta.startsWith(prefijo)

            );

            if (excluir) {

                impuestoContabilizado += valor;

            } else {

                gastos += valor;

            }

        }

        if (cuenta.startsWith(CONFIG.cuentaNoDeducible)) {

            gastoNoDeducible += valor;

        }

    });

    const utilidadBruta = ingresos - costos;

    const utilidadAntesImpuestos = ingresos - costos - gastos;

    const baseGravable =

        utilidadAntesImpuestos + gastoNoDeducible;

    const impuestoRenta = calcularImpuestoRenta(baseGravable);

    const utilidadNeta =

        utilidadAntesImpuestos - impuestoRenta;

    return {

        ingresos,

        costos,

        gastos,

        utilidadBruta,

        utilidadAntesImpuestos,

        gastoNoDeducible,

        baseGravable,

        impuestoRenta,

        impuestoContabilizado,

        utilidadNeta,

        margenBruto: dividirSeguro(utilidadBruta, ingresos),

        margenAntesImpuestos: dividirSeguro(

            utilidadAntesImpuestos,

            ingresos

        ),

        margenNeto: dividirSeguro(utilidadNeta, ingresos),

        tasaEfectivaRenta: utilidadAntesImpuestos > 0

            ? dividirSeguro(impuestoRenta, utilidadAntesImpuestos)

            : null

    };

}


/* =========================================================
   13. RESUMEN ER POR EMPRESA
   ========================================================= */

function calcularERPorEmpresa(filtros) {

    return filtros.empresas.map(empresa => {

        const registros = filtrarRegistros({

            ...filtros,

            empresas: [empresa],

            informe: "ER"

        });

        return {

            empresa,

            tieneDatos: registros.length > 0,

            ...calcularER(registros)

        };

    }).filter(empresa => empresa.tieneDatos);

}


function consolidarER(resultados) {

    const ingresos = sumar(resultados, "ingresos");

    const costos = sumar(resultados, "costos");

    const gastos = sumar(resultados, "gastos");

    const utilidadBruta = sumar(resultados, "utilidadBruta");

    const utilidadAntesImpuestos = sumar(

        resultados,

        "utilidadAntesImpuestos"

    );

    const gastoNoDeducible = sumar(

        resultados,

        "gastoNoDeducible"

    );

    const baseGravable = sumar(resultados, "baseGravable");

    // Se calcula el impuesto individualmente por empresa,
    // evitando compensar las pérdidas de distintas sociedades.

    const impuestoRenta = sumar(resultados, "impuestoRenta");

    const utilidadNeta = sumar(resultados, "utilidadNeta");

    return {

        ingresos,

        costos,

        gastos,

        utilidadBruta,

        utilidadAntesImpuestos,

        gastoNoDeducible,

        baseGravable,

        impuestoRenta,

        utilidadNeta,

        margenBruto: dividirSeguro(utilidadBruta, ingresos),

        margenAntesImpuestos: dividirSeguro(

            utilidadAntesImpuestos,

            ingresos

        ),

        margenNeto: dividirSeguro(utilidadNeta, ingresos),

        tasaEfectivaRenta: utilidadAntesImpuestos > 0

            ? dividirSeguro(impuestoRenta, utilidadAntesImpuestos)

            : null

    };

}


/* =========================================================
   14. ESTADO DE RESULTADOS MES A MES
   ========================================================= */

function calcularMensualER(filtros) {

    const resultados = [];

    let impuestoAnterior = 0;

    for (let mes = 1; mes <= (filtros.mes || 0); mes++) {

        const mensual = calcularERPorEmpresa({

            ...filtros,

            mes,

            periodo: "MENSUAL"

        });

        const acumulado = calcularERPorEmpresa({

            ...filtros,

            mes,

            periodo: "ACUMULADO"

        });

        const totalMensual = consolidarER(mensual);

        const totalAcumulado = consolidarER(acumulado);

        const variacionImpuesto =

            totalAcumulado.impuestoRenta - impuestoAnterior;

        resultados.push({

            mes,

            nombreMes: MESES[mes - 1],

            tieneDatos: mensual.length > 0,

            ...totalMensual,

            impuestoRentaAcumulado:

                totalAcumulado.impuestoRenta,

            ajusteProvisionMensual:

                variacionImpuesto

        });

        impuestoAnterior = totalAcumulado.impuestoRenta;

    }

    return resultados;

}


/* =========================================================
   15. ACTUALIZAR INDICADORES ER
   ========================================================= */

function renderizarIndicadoresER(total) {

    actualizarIndicador("totalIngresos", total.ingresos);

    actualizarIndicador("totalCostos", total.costos);

    actualizarIndicador("totalGastos", total.gastos);

    actualizarIndicador(

        "utilidadAntesImpuestos",

        total.utilidadAntesImpuestos,

        true

    );

    actualizarIndicador(

        "gastoNoDeducible",

        total.gastoNoDeducible

    );

    actualizarIndicador("baseGravable", total.baseGravable);

    actualizarIndicador("impuestoRenta", total.impuestoRenta);

    actualizarIndicador("utilidadNeta", total.utilidadNeta, true);

    escribir("margenBruto", formatoPorcentaje(total.margenBruto));

    escribir(

        "margenAntesImpuestos",

        formatoPorcentaje(total.margenAntesImpuestos)

    );

    escribir("margenNeto", formatoPorcentaje(total.margenNeto));

    escribir(

        "tasaEfectivaRenta",

        formatoPorcentaje(total.tasaEfectivaRenta)

    );

}


function renderizarCalculoRenta(total) {

    actualizarIndicador("rentaIngresos", total.ingresos);

    actualizarIndicador("rentaCostos", total.costos);

    actualizarIndicador("rentaGastos", total.gastos);

    actualizarIndicador(

        "rentaUtilidadAntes",

        total.utilidadAntesImpuestos

    );

    actualizarIndicador(

        "rentaNoDeducible",

        total.gastoNoDeducible

    );

    actualizarIndicador(

        "rentaBaseGravable",

        total.baseGravable

    );

    actualizarIndicador("rentaImpuesto", total.impuestoRenta);

    actualizarIndicador(

        "rentaUtilidadNeta",

        total.utilidadNeta,

        true

    );

}


/* =========================================================
   16. TABLA COMPARATIVA ENTRE EMPRESAS
   ========================================================= */

function filaComparativoER(resultado, total = false) {

    return `

        <tr class="${total ? "total-row" : ""}">

            <td>${escaparHTML(resultado.empresa)}</td>

            <td>${formatoMoneda(resultado.ingresos)}</td>

            <td>${formatoMoneda(resultado.costos)}</td>

            <td>${formatoMoneda(resultado.gastos)}</td>

            <td class="${claseValor(resultado.utilidadAntesImpuestos)}">

                ${formatoMoneda(resultado.utilidadAntesImpuestos)}

            </td>

            <td>${formatoMoneda(resultado.gastoNoDeducible)}</td>

            <td>${formatoMoneda(resultado.baseGravable)}</td>

            <td>${formatoMoneda(resultado.impuestoRenta)}</td>

            <td class="${claseValor(resultado.utilidadNeta)}">

                ${formatoMoneda(resultado.utilidadNeta)}

            </td>

            <td>${formatoPorcentaje(resultado.margenNeto)}</td>

        </tr>

    `;

}


function renderizarComparativoER(resultados, total, etiquetaTotal) {

    const cuerpo = elemento("cuerpoComparativoEmpresas");

    const pie = elemento("totalComparativoEmpresas");

    if (!cuerpo || !pie) return;

    cuerpo.innerHTML = resultados.length

        ? resultados.map(r => filaComparativoER(r)).join("")

        : `<tr><td colspan="10" class="no-data">

            Sin información para el periodo.

           </td></tr>`;

    pie.innerHTML = resultados.some(r => r.tieneDatos)

        ? filaComparativoER({

            empresa: etiquetaTotal,

            ...total

        }, true)

        : "";

}


/* =========================================================
   17. TABLA ESTADO DE RESULTADOS MENSUAL
   ========================================================= */

function renderizarTablaMensualER(resultados, acumulado) {

    const encabezado = elemento("encabezadoMensualER");

    const cuerpo = elemento("cuerpoMensualER");

    if (!encabezado || !cuerpo) return;

    encabezado.innerHTML = `

        <tr>

            <th>Concepto</th>

            ${resultados.map(r =>

                `<th>${r.nombreMes}</th>`

            ).join("")}

            <th>Acumulado</th>

        </tr>

    `;

    const conceptos = [

        { nombre: "Ingresos totales", campo: "ingresos" },

        { nombre: "Costos totales", campo: "costos" },

        {

            nombre: "Utilidad bruta",

            campo: "utilidadBruta",

            clase: "subtotal-row"

        },

        { nombre: "Gastos totales", campo: "gastos" },

        {

            nombre: "Utilidad antes de impuestos",

            campo: "utilidadAntesImpuestos",

            clase: "subtotal-row"

        },

        {

            nombre: "Gasto no deducible de renta (53)",

            campo: "gastoNoDeducible",

            clase: "adjustment-row"

        },

        {

            nombre: "Base gravable provisional",

            campo: "baseGravable",

            clase: "subtotal-row"

        },

        {

            nombre: "Impuesto de renta (35%)",

            campo: "impuestoRenta",

            clase: "tax-row"

        },

        {

            nombre: "Utilidad neta proyectada",

            campo: "utilidadNeta",

            clase: "total-row"

        },

        {

            nombre: "Margen neto",

            campo: "margenNeto",

            porcentaje: true

        }

    ];

    cuerpo.innerHTML = conceptos.map(concepto => {

        const formatear = concepto.porcentaje

            ? formatoPorcentaje

            : formatoMoneda;

        return `

            <tr class="${concepto.clase || ""}">

                <td>${concepto.nombre}</td>

                ${resultados.map(resultado => `

                    <td>

                        ${resultado.tieneDatos

                            ? formatear(resultado[concepto.campo])

                            : "—"}

                    </td>

                `).join("")}

                <td>

                    ${formatear(acumulado[concepto.campo])}

                </td>

            </tr>

        `;

    }).join("");

}


/* =========================================================
   18. TABLA DE IMPUESTO DE RENTA MENSUAL
   ========================================================= */

function renderizarTablaMensualRenta(resultados, acumulado) {

    const cuerpo = elemento("cuerpoMensualRenta");

    const pie = elemento("totalMensualRenta");

    if (!cuerpo || !pie) return;

    cuerpo.innerHTML = resultados.map(resultado => {

        if (!resultado.tieneDatos) {

            return `

                <tr>

                    <td>${resultado.nombreMes}</td>

                    <td colspan="7" class="no-data">

                        Sin información mensual

                    </td>

                </tr>

            `;

        }

        return `

            <tr>

                <td>${resultado.nombreMes}</td>

                <td>

                    ${formatoMoneda(resultado.utilidadAntesImpuestos)}

                </td>

                <td>

                    ${formatoMoneda(resultado.gastoNoDeducible)}

                </td>

                <td>

                    ${formatoMoneda(resultado.baseGravable)}

                </td>

                <td>35%</td>

                <td>

                    ${formatoMoneda(resultado.impuestoRenta)}

                </td>

                <td>

                    ${formatoMoneda(resultado.impuestoRentaAcumulado)}

                </td>

                <td class="${claseValor(resultado.utilidadNeta)}">

                    ${formatoMoneda(resultado.utilidadNeta)}

                </td>

            </tr>

        `;

    }).join("");

    pie.innerHTML = `

        <tr class="total-row">

            <td>ACUMULADO AL CORTE</td>

            <td>

                ${formatoMoneda(acumulado.utilidadAntesImpuestos)}

            </td>

            <td>

                ${formatoMoneda(acumulado.gastoNoDeducible)}

            </td>

            <td>

                ${formatoMoneda(acumulado.baseGravable)}

            </td>

            <td>35%</td>

            <td>—</td>

            <td>

                ${formatoMoneda(acumulado.impuestoRenta)}

            </td>

            <td>

                ${formatoMoneda(acumulado.utilidadNeta)}

            </td>

        </tr>

    `;

}


/* =========================================================
   19. CÁLCULOS DEL ESTADO FINANCIERO EF
   ========================================================= */

function calcularEF(registros) {

    let activos = 0;

    let pasivos = 0;

    let patrimonio = 0;

    registros.forEach(registro => {

        const valor = valorFinanciero(registro);

        switch (registro.clase) {

            case "1":

                activos += valor;

                break;

            case "2":

                pasivos += valor;

                break;

            case "3":

                patrimonio += valor;

                break;

        }

    });

    return {

        activos,

        pasivos,

        patrimonio,

        diferencia: activos - pasivos - patrimonio,

        endeudamiento: dividirSeguro(pasivos, activos),

        participacionPatrimonio: dividirSeguro(

            patrimonio,

            activos

        ),

        apalancamiento: patrimonio !== 0

            ? pasivos / patrimonio

            : null

    };

}


function calcularEFPorEmpresa(filtros) {

    return filtros.empresas.map(empresa => {

        const registros = filtrarRegistros({

            ...filtros,

            empresas: [empresa],

            informe: "EF",

            periodo: "MENSUAL"

        });

        return {

            empresa,

            tieneDatos: registros.length > 0,

            ...calcularEF(registros)

        };

    }).filter(empresa => empresa.tieneDatos);

}


function consolidarEF(resultados) {

    const activos = sumar(resultados, "activos");

    const pasivos = sumar(resultados, "pasivos");

    const patrimonio = sumar(resultados, "patrimonio");

    return {

        activos,

        pasivos,

        patrimonio,

        diferencia: activos - pasivos - patrimonio,

        endeudamiento: dividirSeguro(pasivos, activos),

        participacionPatrimonio: dividirSeguro(

            patrimonio,

            activos

        ),

        apalancamiento: patrimonio !== 0

            ? pasivos / patrimonio

            : null

    };

}


function calcularMensualEF(filtros) {

    const resultados = [];

    for (let mes = 1; mes <= (filtros.mes || 0); mes++) {

        const empresas = calcularEFPorEmpresa({

            ...filtros,

            mes

        });

        resultados.push({

            mes,

            nombreMes: MESES[mes - 1],

            tieneDatos: empresas.length > 0,

            ...consolidarEF(empresas)

        });

    }

    return resultados;

}


/* =========================================================
   20. INDICADORES ESTADO FINANCIERO
   ========================================================= */

function renderizarIndicadoresEF(total) {

    actualizarIndicador("totalActivos", total.activos);

    actualizarIndicador("totalPasivos", total.pasivos);

    actualizarIndicador("totalPatrimonio", total.patrimonio);

    actualizarIndicador("diferenciaBalance", total.diferencia);

    const balance = elemento("diferenciaBalance");

    if (balance) {

        balance.classList.remove(

            "valor-negativo",

            "valor-positivo",

            "valor-cero"

        );

        balance.classList.add(

            Math.abs(total.diferencia) < 1

                ? "valor-positivo"

                : "valor-negativo"

        );

    }

    escribir(

        "nivelEndeudamiento",

        formatoPorcentaje(total.endeudamiento)

    );

    escribir(

        "participacionPatrimonio",

        formatoPorcentaje(total.participacionPatrimonio)

    );

    escribir(

        "apalancamientoFinanciero",

        total.apalancamiento !== null

            ? total.apalancamiento.toFixed(2) + " veces"

            : "—"

    );

}


/* =========================================================
   21. TABLAS DEL ESTADO FINANCIERO
   ========================================================= */

function filaComparativoEF(resultado, total = false) {

    return `

        <tr class="${total ? "total-row" : ""}">

            <td>${escaparHTML(resultado.empresa)}</td>

            <td>${formatoMoneda(resultado.activos)}</td>

            <td>${formatoMoneda(resultado.pasivos)}</td>

            <td>${formatoMoneda(resultado.patrimonio)}</td>

            <td class="${

                resultado.diferencia == null ? "" : Math.abs(resultado.diferencia) < 1

                    ? "valor-positivo"

                    : "valor-negativo"

            }">

                ${formatoMoneda(resultado.diferencia)}

            </td>

            <td>${formatoPorcentaje(resultado.endeudamiento)}</td>

        </tr>

    `;

}


function renderizarComparativoEF(resultados, total, etiquetaTotal) {

    const cuerpo = elemento("cuerpoComparativoEF");

    const pie = elemento("totalComparativoEF");

    if (!cuerpo || !pie) return;

    cuerpo.innerHTML = resultados.length

        ? resultados.map(r => filaComparativoEF(r)).join("")

        : `<tr><td colspan="6" class="no-data">

            Sin información al corte seleccionado.

           </td></tr>`;

    pie.innerHTML = resultados.some(r => r.tieneDatos)

        ? filaComparativoEF({

            empresa: etiquetaTotal,

            ...total

        }, true)

        : "";

}


function renderizarTablaMensualEF(resultados) {

    const encabezado = elemento("encabezadoMensualEF");

    const cuerpo = elemento("cuerpoMensualEF");

    if (!encabezado || !cuerpo) return;

    encabezado.innerHTML = `

        <tr>

            <th>Concepto</th>

            ${resultados.map(r =>

                `<th>${r.nombreMes}</th>`

            ).join("")}

        </tr>

    `;

    const conceptos = [

        { nombre: "Activos", campo: "activos" },

        { nombre: "Pasivos", campo: "pasivos" },

        { nombre: "Patrimonio", campo: "patrimonio" },

        {

            nombre: "Diferencia contable",

            campo: "diferencia"

        },

        {

            nombre: "Nivel de endeudamiento",

            campo: "endeudamiento",

            porcentaje: true

        }

    ];

    cuerpo.innerHTML = conceptos.map(concepto => `

        <tr>

            <td>${concepto.nombre}</td>

            ${resultados.map(resultado => `

                <td>

                    ${!resultado.tieneDatos

                        ? "—"

                        : concepto.porcentaje

                            ? formatoPorcentaje(

                                resultado[concepto.campo]

                            )

                            : formatoMoneda(

                                resultado[concepto.campo]

                            )}

                </td>

            `).join("")}

        </tr>

    `).join("");

}


/* =========================================================
   22. CONFIGURACIÓN GENERAL DE GRÁFICOS
   ========================================================= */

function destruirGrafico(id) {

    if (graficos[id]) {

        graficos[id].destroy();

        delete graficos[id];

    }

}


function destruirTodosGraficos() {

    Object.keys(graficos).forEach(destruirGrafico);

}


function formatoMillones(valor) {

    return "$ " +

        new Intl.NumberFormat("es-CO", {

            maximumFractionDigits: 1

        }).format(valor / 1000000) + " M";

}


function opcionesGrafico() {

    return {

        responsive: true,

        maintainAspectRatio: false,

        interaction: {

            mode: "index",

            intersect: false

        },

        plugins: {

            legend: {

                position: "bottom",

                labels: {

                    usePointStyle: true,

                    padding: 18,

                    font: {

                        size: 11,

                        family: "Inter"

                    }

                }

            },

            tooltip: {

                callbacks: {

                    label: contexto => {

                        const nombre = contexto.dataset.label || "";

                        const valor = contexto.parsed.y;

                        return nombre + ": " + formatoMoneda(valor);

                    }

                }

            }

        },

        scales: {

            x: {

                grid: {

                    display: false

                },

                ticks: {

                    font: {

                        size: 11

                    }

                }

            },

            y: {

                beginAtZero: true,

                ticks: {

                    callback: valor => formatoMillones(valor)

                },

                grid: {

                    color: "#e2e8f0"

                }

            }

        }

    };

}


function crearGrafico(id, tipo, etiquetas, datasets, opciones = null) {

    const canvas = elemento(id);

    if (!canvas) return;

    destruirGrafico(id);

    graficos[id] = new Chart(canvas, {

        type: tipo,

        data: {

            labels: etiquetas,

            datasets

        },

        options: opciones || opcionesGrafico()

    });

}


function crearDataset(nombre, datos, color, tipo = "bar") {

    return {

        label: nombre,

        data: datos,

        backgroundColor: tipo === "line"

            ? color + "20"

            : color,

        borderColor: color,

        borderWidth: tipo === "line" ? 2.5 : 0,

        borderRadius: tipo === "bar" ? 5 : 0,

        tension: 0.3,

        pointRadius: tipo === "line" ? 4 : 0,

        pointHoverRadius: 6,

        spanGaps: false,

        fill: false

    };

}


function serieMensual(resultados, campo) {

    return resultados.map(resultado =>

        resultado.tieneDatos

            ? resultado[campo]

            : null

    );

}


/* =========================================================
   23. GRÁFICOS ESTADO DE RESULTADOS
   ========================================================= */

function renderizarGraficosER(mensual, comparativo, total) {

    const etiquetas = mensual.map(

        resultado => MESES_CORTOS[resultado.mes - 1]

    );

    // Gráfico de ingresos, costos y gastos.

    crearGrafico(

        "graficoMovimientos",

        "bar",

        etiquetas,

        [

            crearDataset(

                "Ingresos",

                serieMensual(mensual, "ingresos"),

                COLORES.ingresos

            ),

            crearDataset(

                "Costos",

                serieMensual(mensual, "costos"),

                COLORES.costos

            ),

            crearDataset(

                "Gastos",

                serieMensual(mensual, "gastos"),

                COLORES.gastos

            )

        ]

    );

    // Gráfico de evolución de la utilidad.

    crearGrafico(

        "graficoUtilidad",

        "line",

        etiquetas,

        [

            crearDataset(

                "Utilidad antes de impuestos",

                serieMensual(mensual, "utilidadAntesImpuestos"),

                COLORES.utilidad,

                "line"

            ),

            crearDataset(

                "Utilidad neta proyectada",

                serieMensual(mensual, "utilidadNeta"),

                COLORES.utilidadNeta,

                "line"

            )

        ]

    );

    // Gráfico mensual de impuesto de renta.

    crearGrafico(

        "graficoRenta",

        "line",

        etiquetas,

        [

            crearDataset(

                "Gasto no deducible (53)",

                serieMensual(mensual, "gastoNoDeducible"),

                COLORES.noDeducible,

                "line"

            ),

            crearDataset(

                "Base gravable",

                serieMensual(mensual, "baseGravable"),

                COLORES.baseGravable,

                "line"

            ),

            crearDataset(

                "Impuesto de renta",

                serieMensual(mensual, "impuestoRenta"),

                COLORES.impuesto,

                "line"

            )

        ]

    );

    // Distribución de costos y gastos.
    // Se utiliza un gráfico de barras porque pueden existir
    // reversiones o valores negativos.

    crearGrafico(

        "graficoDistribucion",

        "bar",

        [

            "Costos",

            "Gastos deducibles según modelo",

            "Gasto no deducible"

        ],

        [

            {

                label: "Composición de egresos",

                data: [

                    total.costos,

                    total.gastos - total.gastoNoDeducible,

                    total.gastoNoDeducible

                ],

                backgroundColor: [

                    COLORES.costos,

                    COLORES.gastos,

                    COLORES.noDeducible

                ],

                borderRadius: 6

            }

        ]

    );

    const empresas = comparativo.map(r => r.empresa);

    // Comparación financiera.

    crearGrafico(

        "graficoComparativoEmpresas",

        "bar",

        empresas,

        [

            crearDataset(

                "Ingresos",

                comparativo.map(r => r.ingresos),

                COLORES.ingresos

            ),

            crearDataset(

                "Costos",

                comparativo.map(r => r.costos),

                COLORES.costos

            ),

            crearDataset(

                "Gastos",

                comparativo.map(r => r.gastos),

                COLORES.gastos

            ),

            crearDataset(

                "Utilidad antes de impuestos",

                comparativo.map(r => r.utilidadAntesImpuestos),

                COLORES.utilidad

            ),

            crearDataset(

                "Utilidad neta proyectada",

                comparativo.map(r => r.utilidadNeta),

                COLORES.utilidadNeta

            )

        ]

    );

    // Comparación tributaria.

    crearGrafico(

        "graficoComparativoRenta",

        "bar",

        empresas,

        [

            crearDataset(

                "Gasto no deducible de renta",

                comparativo.map(r => r.gastoNoDeducible),

                COLORES.noDeducible

            ),

            crearDataset(

                "Base gravable provisional",

                comparativo.map(r => r.baseGravable),

                COLORES.baseGravable

            ),

            crearDataset(

                "Impuesto de renta",

                comparativo.map(r => r.impuestoRenta),

                COLORES.impuesto

            )

        ]

    );

}


/* =========================================================
   24. GRÁFICOS ESTADO FINANCIERO
   ========================================================= */

function renderizarGraficosEF(mensual, comparativo, total) {

    crearGrafico(

        "graficoBalance",

        "bar",

        ["Activos", "Pasivos", "Patrimonio"],

        [

            {

                label: "Estado de situación financiera",

                data: [

                    total.activos,

                    total.pasivos,

                    total.patrimonio

                ],

                backgroundColor: [

                    COLORES.activos,

                    COLORES.pasivos,

                    COLORES.patrimonio

                ],

                borderRadius: 6

            }

        ]

    );

    crearGrafico(

        "graficoEvolucionEF",

        "line",

        mensual.map(r => MESES_CORTOS[r.mes - 1]),

        [

            crearDataset(

                "Activos",

                serieMensual(mensual, "activos"),

                COLORES.activos,

                "line"

            ),

            crearDataset(

                "Pasivos",

                serieMensual(mensual, "pasivos"),

                COLORES.pasivos,

                "line"

            ),

            crearDataset(

                "Patrimonio",

                serieMensual(mensual, "patrimonio"),

                COLORES.patrimonio,

                "line"

            )

        ]

    );

    crearGrafico(

        "graficoComparativoEF",

        "bar",

        comparativo.map(r => r.empresa),

        [

            crearDataset(

                "Activos",

                comparativo.map(r => r.activos),

                COLORES.activos

            ),

            crearDataset(

                "Pasivos",

                comparativo.map(r => r.pasivos),

                COLORES.pasivos

            ),

            crearDataset(

                "Patrimonio",

                comparativo.map(r => r.patrimonio),

                COLORES.patrimonio

            )

        ]

    );

}


/* =========================================================
   25. FILTROS DE CUENTAS CONTABLES
   ========================================================= */

function seleccionarOpcionDetalle(id, opciones) {
    llenarSelect(id, opciones, elemento(id).value);
    return elemento(id).value;
}

function nivelCuentaDetalle(cuenta) {
    return cuenta.length > 6 ? "AUXILIAR" : String(cuenta.length);
}

function actualizarDetalleCuentas() {
    if (!datosOriginales.length) return;

    const empresas = selectorEmpresasDetalle.obtener();
    const datosEmpresa = datosOriginales.filter(registro => empresas.includes(registro.empresa));
    const datosOpciones = empresas.length ? datosEmpresa : datosOriginales;
    const tipos = [
        { valor: "ER", texto: "ER — Estado de resultados" },
        { valor: "EF", texto: "EF — Estado financiero" }
    ];
    const informe = seleccionarOpcionDetalle("filtroInformeDetalle",
        tipos.filter(tipo => datosOpciones.some(registro => registro.informe === tipo.valor))
    );
    const datosInforme = datosEmpresa.filter(registro => registro.informe === informe);
    const anios = [...new Set(datosOpciones.filter(registro => registro.informe === informe)
        .map(registro => registro.anio))].sort((a, b) => b - a);
    const anio = Number(seleccionarOpcionDetalle("filtroAnioDetalle",
        anios.map(valor => ({ valor, texto: valor }))
    ));
    const datosCorte = datosInforme.filter(registro => registro.anio === anio);
    const mes = datosCorte.reduce((ultimo, registro) => Math.max(ultimo, registro.mes), 0);
    filtrosDetalle = { empresas, informe, anio, mes };
    const cobertura = mensajeCobertura(filtrosDetalle);
    escribir("avisoCoberturaDetalle", cobertura);
    mostrar("avisoCoberturaDetalle", Boolean(cobertura));
    encabezadosDetalle = [
        "Cuenta contable",
        "Nombre de la cuenta",
        ...MESES.slice(0, mes),
        informe === "ER" ? "Total acumulado" : "Saldo al corte"
    ];

    const nombresClase = {
        1: "Activos", 2: "Pasivos", 3: "Patrimonio", 4: "Ingresos",
        5: "Gastos", 6: "Costos de ventas", 7: "Costos de producción"
    };
    const clases = [...new Set(datosCorte.map(registro => registro.clase))].sort();
    const clase = seleccionarOpcionDetalle("filtroClaseCuenta", [
        { valor: "TODAS", texto: "Todas las clases" },
        ...clases.map(valor => ({ valor, texto: valor + " - " + nombresClase[valor] }))
    ]);
    const niveles = new Set(datosCorte
        .filter(registro => clase === "TODAS" || registro.clase === clase)
        .map(registro => nivelCuentaDetalle(registro.cuenta)));
    const nivel = seleccionarOpcionDetalle("nivelCuenta", [
        { valor: "TODOS", texto: "Todos los niveles" },
        ...Object.entries({ 1: "Clase", 2: "Grupo", 4: "Cuenta", 6: "Subcuenta", AUXILIAR: "Auxiliares" })
            .filter(([valor]) => niveles.has(valor))
            .map(([valor, texto]) => ({ valor, texto }))
    ]);

    const { cuentas, diferencias } = agruparCuentasDetalle(datosCorte, informe, mes);
    const busqueda = normalizarTexto(elemento("buscadorCuenta").value);
    registrosDetalle = cuentas.filter(cuenta =>
        (clase === "TODAS" || cuenta.cuenta.startsWith(clase)) &&
        (nivel === "TODOS" || nivelCuentaDetalle(cuenta.cuenta) === nivel) &&
        cuenta.textoBusqueda.includes(busqueda)
    );
    elemento("btnExportar").disabled = !registrosDetalle.length;
    const cuentasVisibles = new Set(registrosDetalle.map(registro => registro.cuenta));
    const diferenciasVisibles = diferencias.filter(diferencia => cuentasVisibles.has(diferencia.cuenta));
    const ejemplos = diferenciasVisibles.slice(0, 3).map(({ empresa, cuenta, mes, valor, subtotal }) =>
        empresa + " / " + cuenta + " / " + MESES[mes - 1] +
        " (" + formatoMoneda(valor) + " frente a " + formatoMoneda(subtotal) + ")"
    );
    escribir("avisoDiferenciasJerarquicas", diferenciasVisibles.length
        ? "Diferencias entre cuentas padre y descendientes: " + diferenciasVisibles.length +
          ". Ejemplos: " + ejemplos.join("; ") + ". Se muestran los valores originales."
        : "");
    mostrar("avisoDiferenciasJerarquicas", diferenciasVisibles.length > 0);

    paginaActual = 1;
    renderizarDetalleCuentas();
}

function agruparCuentasDetalle(registros, informe, ultimoMes) {
    const grupos = new Map();
    const cuentas = new Map();
    const diferencias = [];
    const campo = informe === "ER" ? "movimiento" : "saldo";
    // El Excel reutiliza estos c?digos para el total EF y sus componentes.
    const nombresResumenEF = {
        1: "ACTIVOS",
        2: "PASIVOS",
        2365: "PASIVOS POR RETENCIONES CORRIENTES"
    };

    for (const registro of registros) {
        const clave = JSON.stringify([registro.empresa, registro.mes]);
        if (!grupos.has(clave)) grupos.set(clave, new Map());
        const grupo = grupos.get(clave);
        if (!grupo.has(registro.cuenta)) {
            grupo.set(registro.cuenta, { resumen: null, desglose: null, totalEF: null });
        }
        const importe = grupo.get(registro.cuenta);
        const tipo = registro.nit || registro.tercero ? "desglose" : "resumen";
        importe[tipo] = (importe[tipo] ?? 0) + registro[campo];
        if (informe === "EF" && tipo === "resumen" &&
            normalizarTexto(registro.nombreCuenta) === nombresResumenEF[registro.cuenta]) {
            importe.totalEF = (importe.totalEF ?? 0) + registro.saldo;
        }

        if (!cuentas.has(registro.cuenta)) {
            cuentas.set(registro.cuenta, {
                cuenta: registro.cuenta,
                nombres: new Set(),
                meses: Array(ultimoMes).fill(null)
            });
        }
        if (registro.nombreCuenta) cuentas.get(registro.cuenta).nombres.add(registro.nombreCuenta);
    }

    for (const [clave, grupo] of grupos) {
        const [empresa, mes] = JSON.parse(clave);
        const subtotales = new Map();
        for (const [cuenta, { resumen, desglose, totalEF }] of grupo) {
            // El resumen existente representa el importe registrado para este c?digo.
            const valor = totalEF ?? resumen ?? desglose;
            const meses = cuentas.get(cuenta).meses;
            meses[mes - 1] = (meses[mes - 1] ?? 0) + valor;

            // Cada cuenta aporta una sola vez al padre registrado m?s cercano.
            for (let longitud = cuenta.length - 1; longitud > 0; longitud--) {
                const padre = cuenta.slice(0, longitud);
                if (!grupo.has(padre)) continue;
                subtotales.set(padre, (subtotales.get(padre) ?? 0) + valor);
                break;
            }
        }
        for (const [cuenta, subtotal] of subtotales) {
            const { resumen, desglose, totalEF } = grupo.get(cuenta);
            const valor = totalEF ?? resumen ?? desglose;
            if (Math.abs(valor - subtotal) >= 0.01) {
                diferencias.push({ empresa, cuenta, mes, valor, subtotal });
            }
        }
    }

    return {
        cuentas: [...cuentas.values()]
            .sort((a, b) => a.cuenta.localeCompare(b.cuenta, "es"))
            .map(({ cuenta, nombres, meses }) => ({
                cuenta,
                nombreCuenta: nombres.values().next().value || "",
                textoBusqueda: normalizarTexto([cuenta, ...nombres].join(" ")),
                meses,
                cierre: informe === "ER"
                    ? meses.reduce((total, valor) => total + (valor ?? 0), 0)
                    : meses[ultimoMes - 1]
            })),
        diferencias
    };
}

function renderizarDetalleCuentas() {

    const cuerpo = elemento("cuerpoDetalleCuentas");

    if (!cuerpo) return;

    const totalRegistros = registrosDetalle.length;

    const totalPaginas = Math.max(

        1,

        Math.ceil(totalRegistros / CONFIG.registrosPorPagina)

    );

    paginaActual = Math.min(

        Math.max(paginaActual, 1),

        totalPaginas

    );

    const inicio =

        (paginaActual - 1) * CONFIG.registrosPorPagina;

    const registros = registrosDetalle.slice(

        inicio,

        inicio + CONFIG.registrosPorPagina

    );

    elemento("encabezadoDetalleCuentas").innerHTML = encabezadosDetalle
        .map(titulo => '<th scope="col">' + escaparHTML(titulo) + '</th>')
        .join("");

    cuerpo.innerHTML = registros.length
        ? registros.map(registro => {
            const valores = [...registro.meses, registro.cierre].map(valor => {
                const clase = valor === null ? "valor-sin-dato" : valor <= 0 ? claseValor(valor) : "";
                return '<td class="' + clase + '">' +
                    (valor === null ? "—" : formatoMoneda(valor)) + "</td>";
            }).join("");
            return `<tr>
                <td>${escaparHTML(registro.cuenta)}</td>
                <td>${escaparHTML(registro.nombreCuenta || "—")}</td>
                ${valores}
            </tr>`;
        }).join("")
        : `<tr><td colspan="${encabezadosDetalle.length}" class="no-data">
            ${filtrosDetalle.empresas.length ? "No se encontraron cuentas." : "Selecciona al menos una empresa."}
           </td></tr>`;

    escribir("cantidadRegistros", totalRegistros.toLocaleString("es-CO") +
        (totalRegistros === 1 ? " cuenta encontrada" : " cuentas encontradas"));
    const columna = filtrosDetalle.informe === "ER" ? "Movimiento mes a mes" : "Nuevo saldo";
    escribir("columnaOrigen", "Columna utilizada: " + columna + " | Signo original");

    escribir(

        "infoPagina",

        `Página ${paginaActual} de ${totalPaginas}`

    );

    const btnAnterior = elemento("btnAnterior");

    const btnSiguiente = elemento("btnSiguiente");

    if (btnAnterior) {

        btnAnterior.disabled = paginaActual <= 1;

    }

    if (btnSiguiente) {

        btnSiguiente.disabled = paginaActual >= totalPaginas;

    }

}


/* =========================================================
   27. EXPORTACIÓN A EXCEL
   ========================================================= */

function exportarExcel() {

    if (!registrosDetalle.length) {

        alert("No existen registros para exportar.");

        return;

    }

    const libro = XLSX.utils.book_new();

    const hojaDetalle = XLSX.utils.aoa_to_sheet([
        encabezadosDetalle,
        ...registrosDetalle.map(registro => [
            registro.cuenta,
            registro.nombreCuenta,
            ...registro.meses,
            registro.cierre
        ])
    ]);
    hojaDetalle["!cols"] = [{ wch: 18 }, { wch: 40 },
        ...encabezadosDetalle.slice(2).map(titulo => ({ wch: Math.max(16, titulo.length + 2) }))
    ];

    XLSX.utils.book_append_sheet(libro, hojaDetalle, "Detalle contable");
    const { empresas, informe, anio, mes } = filtrosDetalle;
    const filtros = filtrosActuales;
    const generado = new Date().toLocaleString(CONFIG.idioma);
    const metadatos = [
        ["Hoja", "Empresas seleccionadas", "Informe", "Año", "Periodo", "Fecha de generación", "Cobertura"],
        ["Detalle contable", empresas.join(" + "), informe, anio,
            mes === 1 ? MESES[0] : "Enero - " + MESES[mes - 1], generado, mensajeCobertura(filtrosDetalle)]
    ];
    const agregarMetadatosResumen = (hoja, acumulado) => {
        const corte = filtros.mes ? MESES[filtros.mes - 1] : "Sin corte";
        metadatos.push([hoja, filtros.empresas.join(" + "), filtros.informe, filtros.anio,
            acumulado && filtros.mes > 1 ? "Enero - " + corte : corte, generado, mensajeCobertura(filtros)]);
    };

    if (filtros.informe === "ER") {

        const resultados = calcularERPorEmpresa(filtros);

        const resumen = resultados.map(r => ({

            Empresa: r.empresa,

            Ingresos: r.ingresos,

            Costos: r.costos,

            Gastos: r.gastos,

            "Utilidad antes de impuestos":

                r.utilidadAntesImpuestos,

            "Gasto no deducible cuenta 53":

                r.gastoNoDeducible,

            "Base gravable provisional":

                r.baseGravable,

            "Impuesto de renta":

                r.impuestoRenta,

            "Utilidad neta proyectada":

                r.utilidadNeta,

            "Margen neto %":

                r.margenNeto

        }));

        XLSX.utils.book_append_sheet(

            libro,

            XLSX.utils.json_to_sheet(resumen),

            "Resumen ER"

        );
        agregarMetadatosResumen("Resumen ER", filtros.periodo === "ACUMULADO");

        const mensual = calcularMensualER(filtros)

            .filter(r => r.tieneDatos)

            .map(r => ({

                Mes: r.nombreMes,

                Ingresos: r.ingresos,

                Costos: r.costos,

                Gastos: r.gastos,

                "Utilidad antes de impuestos":

                    r.utilidadAntesImpuestos,

                "Gasto no deducible cuenta 53":

                    r.gastoNoDeducible,

                "Base gravable":

                    r.baseGravable,

                "Impuesto mensual":

                    r.impuestoRenta,

                "Impuesto acumulado":

                    r.impuestoRentaAcumulado,

                "Ajuste provisión mensual":

                    r.ajusteProvisionMensual,

                "Utilidad neta":

                    r.utilidadNeta

            }));

        XLSX.utils.book_append_sheet(

            libro,

            XLSX.utils.json_to_sheet(mensual),

            "ER mensual"

        );
        agregarMetadatosResumen("ER mensual", true);

    } else {

        const resultados = calcularEFPorEmpresa(filtros);

        const resumen = resultados.map(r => ({

            Empresa: r.empresa,

            Activos: r.activos,

            Pasivos: r.pasivos,

            Patrimonio: r.patrimonio,

            "Diferencia contable": r.diferencia,

            "Endeudamiento %": r.endeudamiento

        }));

        XLSX.utils.book_append_sheet(

            libro,

            XLSX.utils.json_to_sheet(resumen),

            "Resumen EF"

        );
        agregarMetadatosResumen("Resumen EF", false);

    }

    const informacion = XLSX.utils.aoa_to_sheet(metadatos);
    informacion["!cols"] = [25, 45, 12, 10, 24, 24, 50].map(wch => ({ wch }));
    XLSX.utils.book_append_sheet(libro, informacion, "Información del reporte");

    const nombreEmpresa = empresas.length === empresasDisponibles.length ? "TODAS"
        : empresas.join("_Y_").replace(/[^a-zA-Z0-9_-]/g, "_").slice(0, 100);

    const nombreArchivo =

        `BP_RYS_${nombreEmpresa}_${informe}_` +

        `${anio}_${String(mes).padStart(2, "0")}.xlsx`;

    XLSX.writeFile(libro, nombreArchivo);

}


/* =========================================================
   28. VALIDACIÓN DE COBERTURA DEL PERIODO
   ========================================================= */

function mensajeCobertura({ empresas, informe, anio, mes }) {
    if (!empresas.length) return "Selecciona al menos una empresa.";
    if (!mes) return "Sin información de " + informe + " para " + empresas.join(", ") +
        " en " + anio + ".";
    const empresasConCorte = new Set(datosOriginales
        .filter(registro => registro.informe === informe && registro.anio === anio && registro.mes === mes)
        .map(registro => registro.empresa));
    const empresasSinCorte = empresas.filter(empresa => !empresasConCorte.has(empresa));
    return empresasSinCorte.length
        ? "Sin información para " + empresasSinCorte.join(", ") + " en " +
            MESES[mes - 1] + " de " + anio + " (" + informe + "). Los resultados pueden estar incompletos."
        : "";
}


function informarCobertura(filtros) {
    const cobertura = mensajeCobertura(filtros);
    const mensajes = cobertura ? [cobertura] : [];

    if (advertencias.length) {

        mensajes.push(...advertencias.slice(0, 3));

    }

    if (mensajes.length) {

        escribir("errorMessage", mensajes.join(" | "));

        mostrar("errorContainer", true);

    } else {

        mostrar("errorContainer", false);

    }

}


/* =========================================================
   29. ACTUALIZACIÓN PRINCIPAL DEL DASHBOARD
   ========================================================= */

function renderizarEmpresaSeleccionada(empresas) {
    escribir("empresaSeleccionada", empresas.length ? empresas.join(" + ") : "Seleccionar empresas");
    mostrar("empresaSeleccionada", empresas.length === 0);
    const etiquetas = elemento("empresasSeleccionadasEtiquetas");
    etiquetas.replaceChildren(...empresas.map(empresa => {
        const etiqueta = document.createElement("button");
        etiqueta.type = "button";
        etiqueta.className = "empresa-etiqueta";
        etiqueta.textContent = empresa + " ×";
        etiqueta.setAttribute("aria-label", "Quitar " + empresa + " de la selección principal");
        etiqueta.addEventListener("click", () => {
            selectorEmpresasPrincipal.seleccionar(empresas.filter(nombre => nombre !== empresa));
            actualizarFiltrosPrincipales();
            elemento("filtroEmpresa").querySelector("summary").focus();
        });
        return etiqueta;
    }));
}


function etiquetaTotalEmpresas(empresas) {
    return empresas.length === empresasDisponibles.length ? "TOTAL GRUPO" : "TOTAL SELECCIONADO";
}


function prepararComparativo(empresas, resultados) {
    const porEmpresa = new Map(resultados.map(resultado => [resultado.empresa, resultado]));
    return empresas.map(empresa => porEmpresa.get(empresa) ?? { empresa });
}


function actualizarDashboard() {

    if (!datosOriginales.length) return;

    const filtros = leerFiltros();

    destruirTodosGraficos();

    renderizarEmpresaSeleccionada(filtros.empresas);

    const nombrePeriodo = filtros.mes

        ? MESES[filtros.mes - 1] + " " + filtros.anio

        : "Sin información";

    escribir(

        "periodoSeleccionado",

        filtros.informe === "ER" &&

        filtros.periodo === "ACUMULADO" &&

        filtros.mes

            ? `Enero - ${nombrePeriodo}`

            : nombrePeriodo

    );

    const ultimoMes = obtenerUltimoMes(

        filtros.anio,

        filtros.informe,

        filtros.empresas

    );

    escribir(

        "fechaCorte",

        ultimoMes

            ? MESES[ultimoMes - 1] + " " + filtros.anio

            : "Sin información"

    );

    const mostrarResultados = filtros.empresas.length > 0 && Boolean(filtros.mes);
    mostrar("seccionER", mostrarResultados && filtros.informe === "ER");

    mostrar("seccionEF", mostrarResultados && filtros.informe === "EF");

    const filtroPeriodo = elemento("filtroPeriodo");

    if (filtroPeriodo) {

        filtroPeriodo.disabled = filtros.informe === "EF";

    }

    informarCobertura(filtros);
    if (!mostrarResultados) return;

    if (filtros.informe === "ER") {

        actualizarDashboardER(filtros);

    } else {

        actualizarDashboardEF(filtros);

    }

}


/* =========================================================
   30. ACTUALIZACIÓN ESPECÍFICA ER
   ========================================================= */

function actualizarDashboardER(filtros) {

    // Indicadores de la empresa seleccionada.

    const resultados = calcularERPorEmpresa(filtros);

    const total = consolidarER(resultados);

    const comparativo = prepararComparativo(filtros.empresas, resultados);

    const mensual = calcularMensualER(filtros);

    const resultadosAcumulados = calcularERPorEmpresa({

        ...filtros,

        periodo: "ACUMULADO"

    });

    const acumulado = consolidarER(resultadosAcumulados);

    renderizarIndicadoresER(total);

    renderizarCalculoRenta(total);

    const etiquetaTotal = etiquetaTotalEmpresas(filtros.empresas);
    renderizarComparativoER(comparativo, total, etiquetaTotal);

    renderizarTablaMensualER(mensual, acumulado);

    renderizarTablaMensualRenta(mensual, acumulado);

    renderizarGraficosER(mensual, comparativo, total);

    // Si no hay datos, no presentar ceros como cifras reales.

    if (!resultados.length) {

        [

            "totalIngresos",

            "totalCostos",

            "totalGastos",

            "utilidadAntesImpuestos",

            "gastoNoDeducible",

            "baseGravable",

            "impuestoRenta",

            "utilidadNeta",

            "rentaIngresos",

            "rentaCostos",

            "rentaGastos",

            "rentaUtilidadAntes",

            "rentaNoDeducible",

            "rentaBaseGravable",

            "rentaImpuesto",

            "rentaUtilidadNeta"

        ].forEach(id => escribir(id, "—"));

    }

}


/* =========================================================
   31. ACTUALIZACIÓN ESPECÍFICA EF
   ========================================================= */

function actualizarDashboardEF(filtros) {

    const resultados = calcularEFPorEmpresa(filtros);

    const total = consolidarEF(resultados);

    const comparativo = prepararComparativo(filtros.empresas, resultados);

    const mensual = calcularMensualEF(filtros);

    renderizarIndicadoresEF(total);

    const etiquetaTotal = etiquetaTotalEmpresas(filtros.empresas);
    renderizarComparativoEF(comparativo, total, etiquetaTotal);

    renderizarTablaMensualEF(mensual);

    renderizarGraficosEF(mensual, comparativo, total);

    if (!resultados.length) {

        [

            "totalActivos",

            "totalPasivos",

            "totalPatrimonio",

            "diferenciaBalance"

        ].forEach(id => escribir(id, "—"));

    }

}


/* =========================================================
   32. LIMPIAR FILTROS
   ========================================================= */

function limpiarFiltros() {

    selectorEmpresasPrincipal.seleccionar(empresasDisponibles);

    if (elemento("filtroInforme")) {

        elemento("filtroInforme").value = "ER";

    }

    if (elemento("filtroAnio")) {

        elemento("filtroAnio").value = aniosDisponibles[0];

    }

    if (elemento("filtroPeriodo")) {

        elemento("filtroPeriodo").value = "ACUMULADO";

    }

    actualizarFiltroMes();

    if (elemento("filtroMes")) {

        elemento("filtroMes").value = "ULTIMO";

    }

    actualizarDashboard();

}


/* =========================================================
   33. EVENTOS DEL DASHBOARD
   ========================================================= */

function configurarEventos() {

    for (const id of ["filtroInforme", "filtroAnio"]) {
        elemento(id)?.addEventListener("change", actualizarFiltrosPrincipales);
    }

    [

        "filtroMes",

        "filtroPeriodo"

    ].forEach(id => {

        elemento(id)?.addEventListener(

            "change",

            actualizarDashboard

        );

    });

    for (const id of [
        "filtroInformeDetalle", "filtroAnioDetalle",
        "filtroClaseCuenta", "nivelCuenta"
    ]) {
        elemento(id)?.addEventListener("change", actualizarDetalleCuentas);
    }
    elemento("buscadorCuenta")?.addEventListener("input", actualizarDetalleCuentas);

    elemento("btnActualizar")?.addEventListener(

        "click",

        cargarExcel

    );

    elemento("btnLimpiar")?.addEventListener(

        "click",

        limpiarFiltros

    );

    elemento("btnExportar")?.addEventListener(

        "click",

        exportarExcel

    );

    elemento("btnAnterior")?.addEventListener("click", () => {

        if (paginaActual > 1) {

            paginaActual--;

            renderizarDetalleCuentas();

        }

    });

    elemento("btnSiguiente")?.addEventListener("click", () => {

        const totalPaginas = Math.ceil(

            registrosDetalle.length / CONFIG.registrosPorPagina

        );

        if (paginaActual < totalPaginas) {

            paginaActual++;

            renderizarDetalleCuentas();

        }

    });

}


/* =========================================================
   34. INICIALIZACIÓN DE LA APLICACIÓN
   ========================================================= */

document.addEventListener("DOMContentLoaded", () => {

    console.log(

        "BP GRUPO RYS - Dashboard Financiero iniciado"

    );

    selectorEmpresasPrincipal = crearSelectorEmpresas("filtroEmpresa", actualizarFiltrosPrincipales);
    selectorEmpresasDetalle = crearSelectorEmpresas("filtroEmpresaDetalle", actualizarDetalleCuentas);
    configurarEventos();

    cargarExcel();

});


/* =========================================================
   FIN DEL ARCHIVO APP.JS
   BP GRUPO RYS
   ========================================================= */
