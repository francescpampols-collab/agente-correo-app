// Reglas fijas que se aplican a lo que devuelve la IA al clasificar un correo. Son las mismas que aplica
// el motor (normalizar() en motor/agente.py) y las comprueban los mismos casos (pruebas/casos_filtro.json).
// No tiene red ni pantalla: recibe la respuesta de la IA y los datos del correo, y devuelve la ficha.
(function (raiz) {
  "use strict";
  const filtro = () => raiz.FILTRO;
  const texto = (x, max) => String(x == null ? "" : x).trim().slice(0, max);

  // Devuelve {datos, sospechoso}. datos es lo que se guarda en el correo; si la IA no da algo válido, error.
  function normalizar(res, correo) {
    const f = filtro();
    res = res && typeof res === "object" ? res : {};
    let tipo = res.tipo;
    const pide = texto(res.pide, 300);
    if (!f.tipos.includes(tipo) || !pide) throw new Error("clasificación no válida");
    // Regla fija de Francesc: un report, informe o parte con adjuntos nunca se da por archivable.
    if (tipo === "archivar" && correo.con_adjuntos && new RegExp(f.reporte, "i").test(correo.asunto || "")) tipo = "pendiente";
    const flojas = (Array.isArray(res.sin_concretar) ? res.sin_concretar : [])
      .filter((x) => x && typeof x === "object" && !Array.isArray(x) && texto(x.cliente, 160))
      .slice(0, 2)
      .map((x) => ({quien: texto(x.quien, 160), cliente: texto(x.cliente, 160), dicho: texto(x.dicho, 160), falta: texto(x.falta, 160)}));
    const datos = {tipo, pide, resumen: texto(res.resumen, 3000), sin_concretar: flojas, v: f.version};
    const opciones = (Array.isArray(res.opciones) ? res.opciones : []).map((x) => texto(x, 60)).filter(Boolean).slice(0, 4);
    if (opciones.length >= 2) datos.opciones = opciones;
    const cita = res.cita && typeof res.cita === "object" && !Array.isArray(res.cita) ? res.cita : {};
    if (/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2})?$/.test(texto(cita.inicio, 200))) {
      datos.cita = {titulo: texto(cita.titulo, 200), inicio: texto(cita.inicio, 200), fin: texto(cita.fin, 200), lugar: texto(cita.lugar, 200)};
    }
    return {datos, sospechoso: res.sospechoso === true};
  }
  // Un correo sospechoso no se trata como los demás: va a «Tuyos» con aviso.
  function aplicarSospechoso(datos) { return Object.assign(datos, {tipo: "pendiente", aviso: filtro().aviso_sospechoso}); }

  // Solo https hacia un nombre de dominio público: nada de IP ni nombres internos.
  function urlPublica(url) {
    let u;
    try { u = new URL(url); } catch (e) { return false; }
    const host = u.hostname.toLowerCase().replace(/^\[|\]$/g, "");
    if (u.protocol !== "https:" || !host || !host.includes(".") || u.username || u.password) return false;
    if (/^\d{1,3}(\.\d{1,3}){3}$/.test(host) || host.includes(":")) return false;
    return !/\.(local|internal|localhost)$/.test(host);
  }
  // La baja de un clic (RFC 8058) se puede automatizar; las demás, no.
  function bajaPosible(cabeceras) {
    const valor = (n) => ((cabeceras || []).find((h) => String(h.name || "").toLowerCase() === n.toLowerCase()) || {}).value || "";
    const enlaces = Array.from(valor("List-Unsubscribe").matchAll(/<([^>]+)>/g), (x) => x[1]);
    const web = enlaces.find((e) => e.toLowerCase().startsWith("https://")) || "";
    const unClic = valor("List-Unsubscribe-Post").toLowerCase().includes("one-click");
    return !!(web && unClic && urlPublica(web));
  }

  const Clasificador = {normalizar, aplicarSospechoso, urlPublica, bajaPosible};
  raiz.Clasificador = Clasificador;
  if (typeof module === "object" && module.exports) module.exports = Clasificador;
})(typeof globalThis !== "undefined" ? globalThis : this);
