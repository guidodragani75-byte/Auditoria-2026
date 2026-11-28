// ==================================================================
// CONTROL OPERATIVO — CUIT 30707519092 (Presencia Link1 + Auditoría AC)
// ==================================================================

const OPERATIVO_CUIT_OBJETIVO = "30707519092";
const OPERATIVO_VENCIMIENTO   = "31/12/2026";

/**
 * Calcula en vivo desde Hoja Madre los indicadores de gestión operativa
 * para el CUIT 30707519092 (Col C), agrupando por Codigo_SRT (Col H)
 * y contando empleados únicos por Clave_Empleado_SRT (Col AN).
 * Siempre lee directo desde Madre (sin caché estática) para actualizar al abrir o refrescar.
 */
function obtenerDatosControlOperativo() {
  const t0 = new Date().getTime();
  try {
    const ss = _getSpreadsheet_();
    const sheetMadre = ss.getSheetByName(CONFIG.HOJA_MADRE_NAME);
    if (!sheetMadre || sheetMadre.getLastRow() < 2) {
      return _respuestaOperativaVacia_("La Hoja Madre no contiene filas de datos.");
    }

    const ultFila = sheetMadre.getLastRow();
    const numRows = ultFila - 1;
    const maxCols = sheetMadre.getLastColumn();

    // Lectura columnar optimizada en bloques mínimos para evitar límites de memoria
    // Bloque 1: Col C (3) a Col H (8) -> 6 columnas:
    // offset 0: Cuit_Contrato (C)
    // offset 1: Nombre_del_contrato (D)
    // offset 3: Nombre_Organismo (F)
    // offset 4: Nombre_del_Establecimiento (G)
    // offset 5: Codigo_SRT (H)
    const bloqueCH = sheetMadre.getRange(2, CONFIG.COL_CUIT_CONTRATO + 1, numRows, 6).getValues();

    // Bloque 2: Col M (13) a Col O (15) -> 3 columnas:
    // offset 0: CUIL_Empleado (M)
    // offset 1: Apellido_y_Nombre (N)
    // offset 2: Prestador (O)
    const bloqueMO = sheetMadre.getRange(2, CONFIG.COL_CUIL + 1, numRows, 3).getValues();

    // Columnas individuales clave
    const colT  = sheetMadre.getRange(2, CONFIG.COL_ESTUDIO + 1, numRows, 1).getValues();       // Estudio_a_Realizar
    const colAC = sheetMadre.getRange(2, CONFIG.COL_RESULTADO + 1, numRows, 1).getValues();     // Resultado (auditoria)
    const colAG = sheetMadre.getRange(2, CONFIG.COL_ADJUNTO_1 + 1, numRows, 1).getValues();     // Link1

    const colANIdx1Based = (CONFIG.COL_CLAVE_EMPLEADO !== undefined ? CONFIG.COL_CLAVE_EMPLEADO : 39) + 1;
    const colAN = maxCols >= colANIdx1Based
      ? sheetMadre.getRange(2, colANIdx1Based, numRows, 1).getValues()
      : null;

    const estabMap = new Map();
    let nombreContratoDetectado = "";
    let totalFilasCuit = 0;

    for (let i = 0; i < numRows; i++) {
      const cuitNorm = String(bloqueCH[i][0] || "").replace(/\D/g, "");
      if (cuitNorm !== OPERATIVO_CUIT_OBJETIVO) continue;

      const estudio = String(colT[i][0] || "").trim();
      if (estudio.toLowerCase().includes("no posee")) continue;

      const srt = String(bloqueCH[i][5] || "").trim();
      if (srt.toUpperCase().startsWith("D-")) continue;

      const cuil = String(bloqueMO[i][0] || "").trim();
      const rawAN = colAN ? String(colAN[i][0] || "").trim() : "";
      const estabNombre = String(bloqueCH[i][4] || "").trim();

      // Saltar filas completamente vacías
      if (!rawAN && !cuil && !srt && !estabNombre) continue;

      if (!nombreContratoDetectado) {
        const nomC = String(bloqueCH[i][1] || "").trim();
        if (nomC) nombreContratoDetectado = nomC;
      }

      const cuitOrgNorm = String(bloqueCH[i][2] || "").replace(/\D/g, "");
      const orgNombre = String(bloqueCH[i][3] || "").trim() || "Sin organismo";
      const prestadorRaw = String(bloqueMO[i][2] || "").trim();
      const link1 = String(colAG[i][0] || "").trim();
      const resAC = String(colAC[i][0] || "").trim();

      const tieneLink1 = Boolean(link1 && link1 !== "-");
      const tieneAC = resAC !== "";

      // Establecimiento único por CUIT_Organismo (Col E) + Codigo_SRT (Col H)
      // para evitar colisiones cuando distintos organismos comparten el mismo nro SRT (ej. 98 y 101)
      const orgKey = cuitOrgNorm || orgNombre.toUpperCase();
      const estabKey = orgKey + "|||" + (srt || ("SIN_SRT|" + estabNombre.toUpperCase()));
      if (!estabMap.has(estabKey)) {
        estabMap.set(estabKey, {
          srt: srt || "-",
          cuitOrganismo: cuitOrgNorm,
          establecimiento: estabNombre || "(Sin establecimiento)",
          organismo: orgNombre,
          prestadores: new Set(),
          empleados: new Map(), // clave AN -> { totalFilas, filasConLink1, filasConAC }
          totalEstudios: 0,
          estudiosConLink1: 0,
          estudiosConAC: 0,
          estudiosConLinkSinAC: 0
        });
      }

      const estObj = estabMap.get(estabKey);
      if (estObj.establecimiento === "(Sin establecimiento)" && estabNombre) {
        estObj.establecimiento = estabNombre;
      }
      if (estObj.organismo === "Sin organismo" && orgNombre !== "Sin organismo") {
        estObj.organismo = orgNombre;
      }
      if (prestadorRaw && prestadorRaw !== "-") {
        estObj.prestadores.add(prestadorRaw);
      }

      // Clave única de empleado para el establecimiento en Col AN
      const empKey = rawAN || (cuil + "_" + (srt || "SIN_SRT"));
      if (!estObj.empleados.has(empKey)) {
        estObj.empleados.set(empKey, {
          totalFilas: 0,
          filasConLink1: 0,
          filasConAC: 0
        });
      }

      const empObj = estObj.empleados.get(empKey);
      empObj.totalFilas++;
      if (tieneLink1) empObj.filasConLink1++;
      if (tieneAC) empObj.filasConAC++;

      estObj.totalEstudios++;
      if (tieneLink1) estObj.estudiosConLink1++;
      if (tieneAC) estObj.estudiosConAC++;
      if (tieneLink1 && !tieneAC) estObj.estudiosConLinkSinAC++;

      totalFilasCuit++;
    }

    if (estabMap.size === 0) {
      return _respuestaOperativaVacia_(
        "No se encontraron registros válidos en Madre para el CUIT " + OPERATIVO_CUIT_OBJETIVO + "."
      );
    }

    const establecimientos = [];
    const orgMap = new Map();

    // Contadores globales
    let totEmpleados = 0;
    let totEmpConLink = 0;
    let totEmpSinLink = 0;
    let totEmpAuditados = 0;
    let totEmpConLinkSinAuditar = 0;
    let totEmpConLinkAuditados = 0;
    let totEstudios = 0;
    let totEstudiosConLink1 = 0;
    let totEstudiosConAC = 0;
    let totEstudiosConLinkSinAC = 0;

    let estabSinPres = 0;
    let estabAsistParcial = 0;
    let estabCompleto = 0;
    let empEnSinPres = 0;

    let estabConPdf = 0;
    let empTotalEnEstabConPdf = 0;
    let audNinguno = 0;
    let audParcial = 0;
    let audTotal = 0;
    let empLinkEnAudNinguno = 0;

    estabMap.forEach((est) => {
      const empTotal = est.empleados.size;
      let empConLink = 0;
      let empAuditados = 0;
      let empConLinkSinAuditar = 0;
      let empConLinkAuditados = 0;

      est.empleados.forEach((e) => {
        const tieneLinkEmp = e.filasConLink1 > 0;
        const esAuditadoEmp = e.filasConAC > 0; // binario: >=1 estudio en AC

        if (tieneLinkEmp) {
          empConLink++;
          if (esAuditadoEmp) empConLinkAuditados++;
          else empConLinkSinAuditar++;
        }
        if (esAuditadoEmp) {
          empAuditados++;
        }
      });

      const empSinLink = empTotal - empConLink;
      const empSinAuditar = empTotal - empAuditados;
      const estudiosPendAC = est.totalEstudios - est.estudiosConAC;

      // Clasificación Presencia (Link1 Col AG)
      let presenciaEstado;
      let presenciaLabel;
      if (empConLink === 0) {
        presenciaEstado = "SIN_PRESENTE";
        presenciaLabel = "Sin ningún presente";
        estabSinPres++;
        empEnSinPres += empTotal;
      } else if (empConLink < empTotal) {
        presenciaEstado = "ASISTENCIA_PARCIAL";
        presenciaLabel = "Asistencia parcial";
        estabAsistParcial++;
      } else {
        presenciaEstado = "COMPLETO";
        presenciaLabel = "Completo (todos con link)";
        estabCompleto++;
      }

      // Clasificación Auditoría (Col AC) — "de los que tienen pdf"
      const tienePdf = empConLink > 0;
      let auditoriaEstado;
      let auditoriaLabel;
      if (!tienePdf) {
        auditoriaEstado = "SIN_PDF";
        auditoriaLabel = "Sin PDF (0 presentes)";
      } else {
        estabConPdf++;
        empTotalEnEstabConPdf += empTotal;
        if (est.estudiosConAC === 0) {
          auditoriaEstado = "NINGUNO";
          auditoriaLabel = "Ningún empleado auditado";
          audNinguno++;
          empLinkEnAudNinguno += empConLink;
        } else if (est.totalEstudios > 0 && est.estudiosConAC === est.totalEstudios) {
          auditoriaEstado = "TOTALMENTE";
          auditoriaLabel = "Totalmente auditado";
          audTotal++;
        } else {
          auditoriaEstado = "PARCIALMENTE";
          auditoriaLabel = "Parcialmente auditado";
          audParcial++;
        }
      }

      const pctPresencia = empTotal > 0 ? Math.round((empConLink / empTotal) * 1000) / 10 : 0;
      const pctAuditadoEmp = empTotal > 0 ? Math.round((empAuditados / empTotal) * 1000) / 10 : 0;
      const pctAuditadoEstudios = est.totalEstudios > 0 ? Math.round((est.estudiosConAC / est.totalEstudios) * 1000) / 10 : 0;

      // Acumular globales
      totEmpleados += empTotal;
      totEmpConLink += empConLink;
      totEmpSinLink += empSinLink;
      totEmpAuditados += empAuditados;
      totEmpConLinkSinAuditar += empConLinkSinAuditar;
      totEmpConLinkAuditados += empConLinkAuditados;
      totEstudios += est.totalEstudios;
      totEstudiosConLink1 += est.estudiosConLink1;
      totEstudiosConAC += est.estudiosConAC;
      totEstudiosConLinkSinAC += est.estudiosConLinkSinAC;

      // Acumular por Organismo
      if (!orgMap.has(est.organismo)) {
        orgMap.set(est.organismo, {
          nombre: est.organismo,
          estabTotal: 0,
          estabSinPres: 0,
          estabAsistParcial: 0,
          estabCompleto: 0,
          estabConPdf: 0,
          audNinguno: 0,
          audParcial: 0,
          audTotal: 0,
          empTotal: 0,
          empConLink: 0,
          empSinLink: 0,
          empAuditados: 0,
          empConLinkSinAuditar: 0,
          empConLinkAuditados: 0,
          estudiosTotal: 0,
          estudiosConAC: 0
        });
      }
      const o = orgMap.get(est.organismo);
      o.estabTotal++;
      if (presenciaEstado === "SIN_PRESENTE") o.estabSinPres++;
      else if (presenciaEstado === "ASISTENCIA_PARCIAL") o.estabAsistParcial++;
      else o.estabCompleto++;

      if (tienePdf) {
        o.estabConPdf++;
        if (auditoriaEstado === "NINGUNO") o.audNinguno++;
        else if (auditoriaEstado === "PARCIALMENTE") o.audParcial++;
        else if (auditoriaEstado === "TOTALMENTE") o.audTotal++;
      }

      o.empTotal += empTotal;
      o.empConLink += empConLink;
      o.empSinLink += empSinLink;
      o.empAuditados += empAuditados;
      o.empConLinkSinAuditar += empConLinkSinAuditar;
      o.empConLinkAuditados += empConLinkAuditados;
      o.estudiosTotal += est.totalEstudios;
      o.estudiosConAC += est.estudiosConAC;

      // Rank operativo para ordenar / priorizar atención:
      // 0: Con PDF sin auditar, 1: Con PDF parcialmente auditado, 2: Sin presente, 3: Totalmente auditado
      let estadoRank = 3;
      if (auditoriaEstado === "NINGUNO") estadoRank = 0;
      else if (auditoriaEstado === "PARCIALMENTE") estadoRank = 1;
      else if (presenciaEstado === "SIN_PRESENTE") estadoRank = 2;

      establecimientos.push({
        srt: est.srt,
        cuitOrganismo: est.cuitOrganismo,
        establecimiento: est.establecimiento,
        organismo: est.organismo,
        prestadores: Array.from(est.prestadores).sort().join(", "),
        empTotal: empTotal,
        empConLink: empConLink,
        empSinLink: empSinLink,
        empAuditados: empAuditados,
        empSinAuditar: empSinAuditar,
        empConLinkSinAuditar: empConLinkSinAuditar,
        pctPresencia: pctPresencia,
        pctAuditadoEmp: pctAuditadoEmp,
        pctAuditadoEstudios: pctAuditadoEstudios,
        totalEstudios: est.totalEstudios,
        estudiosConLink1: est.estudiosConLink1,
        estudiosConAC: est.estudiosConAC,
        estudiosPendAC: estudiosPendAC,
        presenciaEstado: presenciaEstado,
        presenciaLabel: presenciaLabel,
        tienePdf: tienePdf,
        auditoriaEstado: auditoriaEstado,
        auditoriaLabel: auditoriaLabel,
        estadoRank: estadoRank
      });
    });

    const organismos = Array.from(orgMap.values()).map((o) => {
      o.pctPresencia = o.empTotal > 0 ? Math.round((o.empConLink / o.empTotal) * 1000) / 10 : 0;
      o.pctAuditadoEmp = o.empTotal > 0 ? Math.round((o.empAuditados / o.empTotal) * 1000) / 10 : 0;
      o.pctAuditadoEstudios = o.estudiosTotal > 0 ? Math.round((o.estudiosConAC / o.estudiosTotal) * 1000) / 10 : 0;
      return o;
    }).sort((a, b) => (b.empConLinkSinAuditar - a.empConLinkSinAuditar) || (b.empTotal - a.empTotal));

    // Orden inicial por defecto: mayor cantidad de empleados con PDF sin auditar, luego mayor dotación pendiente
    establecimientos.sort((a, b) =>
      (b.empConLinkSinAuditar - a.empConLinkSinAuditar) ||
      (b.empSinAuditar - a.empSinAuditar) ||
      (b.empTotal - a.empTotal)
    );

    const tz = Session.getScriptTimeZone() || "America/Argentina/Buenos_Aires";
    const ahora = new Date();
    const corteFecha = Utilities.formatDate(ahora, tz, "dd/MM/yyyy");
    const corteHora = Utilities.formatDate(ahora, tz, "dd/MM/yyyy HH:mm:ss");
    const t1 = new Date().getTime();

    return {
      status: "OK",
      cuit: OPERATIVO_CUIT_OBJETIVO,
      nombreContrato: nombreContratoDetectado || "CUIT " + OPERATIVO_CUIT_OBJETIVO,
      corte: corteFecha,
      corteHora: corteHora,
      vencimiento: OPERATIVO_VENCIMIENTO,
      tiempoMs: t1 - t0,
      meta: {
        totalOrganismos: organismos.length,
        totalEstablecimientos: establecimientos.length,
        totalEmpleados: totEmpleados,
        totalEstudios: totEstudios,
        totalFilasCuit: totalFilasCuit,

        // Presencia (Link1 Col AG)
        empConLink: totEmpConLink,
        empSinLink: totEmpSinLink,
        pctEmpConLink: totEmpleados > 0 ? Math.round((totEmpConLink / totEmpleados) * 1000) / 10 : 0,
        estabSinPres: estabSinPres,
        estabAsistParcial: estabAsistParcial,
        estabCompleto: estabCompleto,
        empEnSinPres: empEnSinPres,

        // Auditoría (Col AC) — sobre establecimientos con PDF
        estabConPdf: estabConPdf,
        empTotalEnEstabConPdf: empTotalEnEstabConPdf,
        audNinguno: audNinguno,
        audParcial: audParcial,
        audTotal: audTotal,
        empLinkEnAudNinguno: empLinkEnAudNinguno,

        // Empleados & Estudios Auditoría
        empAuditados: totEmpAuditados,
        empSinAuditar: totEmpleados - totEmpAuditados,
        pctEmpAuditados: totEmpleados > 0 ? Math.round((totEmpAuditados / totEmpleados) * 1000) / 10 : 0,
        empConLinkSinAuditar: totEmpConLinkSinAuditar,
        empConLinkAuditados: totEmpConLinkAuditados,
        estudiosConLink1: totEstudiosConLink1,
        estudiosConAC: totEstudiosConAC,
        estudiosPendAC: totEstudios - totEstudiosConAC,
        estudiosConLinkSinAC: totEstudiosConLinkSinAC,
        pctEstudiosAC: totEstudios > 0 ? Math.round((totEstudiosConAC / totEstudios) * 1000) / 10 : 0
      },
      organismos: organismos,
      establecimientos: establecimientos
    };
  } catch (err) {
    console.error("Error en obtenerDatosControlOperativo: " + err.message);
    return _respuestaOperativaVacia_("Error al leer Hoja Madre: " + err.message);
  }
}

function _respuestaOperativaVacia_(mensajeError) {
  const tz = Session.getScriptTimeZone() || "America/Argentina/Buenos_Aires";
  const ahora = new Date();
  return {
    status: mensajeError ? "ERROR" : "OK",
    error: mensajeError || null,
    cuit: OPERATIVO_CUIT_OBJETIVO,
    nombreContrato: "CUIT " + OPERATIVO_CUIT_OBJETIVO,
    corte: Utilities.formatDate(ahora, tz, "dd/MM/yyyy"),
    corteHora: Utilities.formatDate(ahora, tz, "dd/MM/yyyy HH:mm:ss"),
    vencimiento: OPERATIVO_VENCIMIENTO,
    tiempoMs: 0,
    meta: {
      totalOrganismos: 0, totalEstablecimientos: 0, totalEmpleados: 0, totalEstudios: 0,
      empConLink: 0, empSinLink: 0, pctEmpConLink: 0,
      estabSinPres: 0, estabAsistParcial: 0, estabCompleto: 0, empEnSinPres: 0,
      estabConPdf: 0, empTotalEnEstabConPdf: 0, audNinguno: 0, audParcial: 0, audTotal: 0, empLinkEnAudNinguno: 0,
      empAuditados: 0, empSinAuditar: 0, pctEmpAuditados: 0,
      empConLinkSinAuditar: 0, empConLinkAuditados: 0,
      estudiosConLink1: 0, estudiosConAC: 0, estudiosPendAC: 0, estudiosConLinkSinAC: 0, pctEstudiosAC: 0
    },
    organismos: [],
    establecimientos: []
  };
}
