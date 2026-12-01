// Seguimiento de hilos: decide si un correo ya está contestado y qué enviados siguen esperando respuesta.
// Es un módulo sin red ni pantalla: recibe los correos ya leídos de Outlook y devuelve decisiones.
// Así el móvil y el ordenador aplican exactamente el mismo criterio, y se puede probar con casos reales
// (pruebas/hilos.test.mjs).
(function (raiz) {
  "use strict";

  const CORREO = /^[^\s@<>,;]+@[^\s@<>,;]+\.[^\s@<>,;]+$/;
  const PREFIJO_RESP = /^\s*(re|rv|res|aw|sv)\s*:/i;
  const CORTE_CITA = /\n?_{6,}|\n\s*(?:From|De|Enviado|Sent)\s*:|-----\s*(?:Original|Mensaje)/i;
  const DIA = 864e5;

  const sinTildes = (x) => String(x || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
  const direccion = (p) => String(((p || {}).emailAddress || {}).address || "").trim();

  // Tu texto, sin la firma corporativa ni huecos de sobra.
  function limpiarMio(t) {
    let x = String(t || "").replace(/\r/g, "").replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
    const firma = x.search(/\n\s*Francesc(\s+Xavier)?\s+P[aà]mpols[^\n]*\n/i);
    if (firma > 20) x = x.slice(0, firma).trim();
    return x.slice(0, 4000);
  }
  // Solo lo que escribió Francesc: fuera lo que arrastra el correo reenviado o citado debajo.
  function cortarCita(texto) { return limpiarMio(texto).split(CORTE_CITA)[0].trim(); }
  function textoPropio(extracto) {
    return cortarCita(extracto).replace(/\s*Francesc(\s+Xavier)?\s+P[aà]mpols\s+Pampols Packaging[\s\S]*$/i, "").trim();
  }
  function asuntoBase(t) { return sinTildes(String(t || "").replace(/^(\s*(re|rv|fw|fwd|tr|res|aw|sv)\s*:\s*)+/i, "")).replace(/\s+/g, " ").trim(); }
  // Una reacción (un «me gusta») no es un correo.
  function esReaccion(extracto) { return /reacted to your message|ha reaccionado a tu mensaje|reaccion[oó] a tu mensaje/i.test(extracto || ""); }

  // «Pedías respuesta»: hay una pregunta, le pides que conteste o le haces una propuesta. Una instrucción («cancela esto») no cuenta.
  function pideRespuesta(texto) {
    return /\?/.test(texto) || /\b(conf[ií]rma(me|d|dme)?\b|dime\b|decidme|digues|digue'm|digueu|av[ií]sa(me)?\b|quedo a la espera|a la espera de|espero (tu|vuestra|su|tus|vuestros|la teva|la vostra) (respuesta|resposta|confirmaci[oó]n|comentarios)|ya me dices|ya me dir[aá]s|ja em dius|ja em dir[aà]s|c[oó]mo lo ves|com ho veus|qu[eé] te parece|qu[eé] os parece|te paso (nuestra|la|mi) propuesta|os paso (nuestra|la|mi) propuesta|let me know|please confirm|get back to me|look forward to (your|hearing)|what do you think)/i.test(texto);
  }
  // Sin IA: 2 pide respuesta, 0 claramente no la necesita, 1 lo que queda en duda.
  function nivelEspera(texto, asunto) {
    if (pideRespuesta(texto)) return 2;
    const t = String(texto || "").trim();
    if (t.length < 90) return 0;
    if (/^(fw|rv|fwd|tr)\s*:/i.test(asunto || "") && t.length < 200) return 0;
    if (/\b(gracias|gr[aà]cies|thanks|thank you|perfecto|perfecte|de acuerdo|d'acord|lo hablamos|ho parlem|lo vemos|ho veiem|te llamo|et truco|para tu informaci[oó]n|per la teva informaci[oó]|fyi|ok\b)/i.test(t.slice(0, 200))) return 0;
    return 1;
  }

  // ---------- Bandeja: ¿ya contestaste este correo? ----------

  // Tu último envío en cada conversación, a partir de tus enviados.
  function ultimoEnvio(enviados) {
    const mapa = {};
    for (const e of enviados || []) if (e.conversationId && (!mapa[e.conversationId] || e.sentDateTime > mapa[e.conversationId])) mapa[e.conversationId] = e.sentDateTime;
    return mapa;
  }
  // "despues": contestaste después de recibir este mensaje. "antes": tu respuesta en el hilo es anterior a él.
  function estadoHilo(m, mapa) {
    const mia = m && m.conversationId && mapa ? mapa[m.conversationId] : null;
    if (!mia) return null;
    return mia > (m.receivedDateTime || "") ? "despues" : "antes";
  }
  function respondido(m, mapa) {
    const cats = (m && m.categories) || [];
    return cats.includes("Respondido") || cats.includes("Reenviado") || [102, 103, 104].includes(m && m.verbo) || !!estadoHilo(m, mapa);
  }

  // ---------- Esperando: ¿te han contestado? ----------

  // De lo recibido: cuándo escribió otro por última vez en cada conversación, y las respuestas («RE: …») por remitente.
  function indiceRecibidos(recibidos, yo) {
    yo = String(yo || "").toLowerCase();
    const ultimaAjena = {}, respuestasDe = {};
    for (const c of recibidos || []) {
      const de = direccion(c.from).toLowerCase();
      if (c.isDraft || !c.conversationId || !de || de === yo) continue;
      if (!ultimaAjena[c.conversationId] || c.receivedDateTime > ultimaAjena[c.conversationId]) ultimaAjena[c.conversationId] = c.receivedDateTime;
      // Hay quien contesta cambiando el asunto y Outlook lo saca del hilo.
      if (PREFIJO_RESP.test(c.subject || "")) (respuestasDe[de] = respuestasDe[de] || []).push([asuntoBase(c.subject), c.receivedDateTime]);
    }
    return {ultimaAjena, respuestasDe};
  }
  // Uno de los destinatarios contestó («RE: …» con el mismo asunto) en las tres semanas siguientes, aunque fuera de la conversación.
  function contestadoFueraDeHilo(enviado, dirs, indice) {
    const base = asuntoBase(enviado.subject);
    if (base.length < 3) return false;
    const tope = new Date(Date.parse(enviado.sentDateTime) + 21 * DIA).toISOString();
    return dirs.some((a) => (indice.respuestasDe[a.toLowerCase()] || []).some(([asunto, cuando]) => cuando > enviado.sentDateTime && cuando < tope && asunto.startsWith(base)));
  }
  function contestado(enviado, dirs, indice) {
    return (indice.ultimaAjena[enviado.conversationId] || "") > enviado.sentDateTime || contestadoFueraDeHilo(enviado, dirs, indice);
  }
  // En una conversación leída entera: ¿escribió alguien que no eres tú después de tu envío?
  function contestadoEnConversacion(mensajes, fechaEnvio, yo) {
    yo = String(yo || "").toLowerCase();
    return (mensajes || []).some((c) => !c.isDraft && (c.receivedDateTime || "") > fechaEnvio && direccion(c.from).toLowerCase() !== yo);
  }
  function marcaEspera(e, prop) {
    const v = ((e.singleValueExtendedProperties || []).find((p) => !prop || p.id === prop) || {}).value;
    try { return JSON.parse(v || "{}") || {}; } catch (err) { return {}; }
  }

  // Tus enviados que pueden estar esperando respuesta. Solo cuenta tu último envío de cada conversación.
  // opciones: {yo, ahora, diasMin, diasMax, noEspero (Set de ids), propEspera}
  // Devuelve {lista, subir}: los candidatos, y las marcas «no espero» que hay que guardar en el correo.
  function candidatosEspera(enviados, indice, opciones) {
    const yo = String(opciones.yo || "").toLowerCase();
    const fuera = opciones.noEspero || new Set();
    const ordenados = (enviados || []).slice().sort((a, b) => (b.sentDateTime || "").localeCompare(a.sentDateTime || ""));
    const visto = new Set(), lista = [], subir = [];
    for (const e of ordenados) {
      if (!e.conversationId || visto.has(e.conversationId)) continue;
      visto.add(e.conversationId);
      const marca = marcaEspera(e, opciones.propEspera);
      if (marca.x) continue;                                      // «No espero respuesta», dicho en cualquier dispositivo
      if (fuera.has(e.id)) { subir.push([e.id, {x: 1}]); continue; }   // dicho aquí antes de que se guardara en el correo
      const dias = (opciones.ahora - Date.parse(e.sentDateTime)) / DIA;
      if (dias < opciones.diasMin || dias > opciones.diasMax) continue;
      const dirs = (e.toRecipients || []).map(direccion).filter((a) => CORREO.test(a));
      if (!dirs.length || dirs.every((a) => a.toLowerCase() === yo)) continue;
      if (contestado(e, dirs, indice)) continue;
      if (esReaccion(e.bodyPreview)) continue;
      const texto = textoPropio(e.bodyPreview);
      if (texto.length < 12 && !/\?/.test(texto)) continue;    // un «gracias» o un «ok» no espera respuesta
      lista.push({
        id: e.id, asunto: e.subject || "(sin asunto)",
        para: (e.toRecipients || []).map((t) => (t.emailAddress || {}).name || (t.emailAddress || {}).address || "").filter(Boolean),
        dirs, cc: (e.ccRecipients || []).map(direccion).filter((a) => CORREO.test(a) && a.toLowerCase() !== yo),
        fecha: e.sentDateTime, conv: e.conversationId, nivelBuzon: [0, 1, 2].includes(marca.n) ? marca.n : null,
        dias: Math.floor(dias), texto, pide: pideRespuesta(texto),
        // El extracto de Outlook se corta a las pocas líneas: si no cabe entero, hay que leer el correo completo.
        cortado: (e.bodyPreview || "").length >= 240 && texto.length >= 180,
        enlace: e.webLink || "",
      });
    }
    return {lista, subir};
  }
  // En la pestaña van los que pedían respuesta (más antiguos primero); el resto queda aparte, plegado.
  function repartir(lista) {
    return {
      espera: lista.filter((e) => e.nivel === 2).sort((a, b) => a.fecha.localeCompare(b.fecha)),
      otros: lista.filter((e) => e.nivel === 1).sort((a, b) => b.fecha.localeCompare(a.fecha)),
      no: lista.filter((e) => e.nivel === 0).sort((a, b) => b.fecha.localeCompare(a.fecha)),
    };
  }

  const Hilos = {CORREO, sinTildes, limpiarMio, cortarCita, textoPropio, asuntoBase, esReaccion, pideRespuesta, nivelEspera,
    ultimoEnvio, estadoHilo, respondido, indiceRecibidos, contestadoFueraDeHilo, contestado, contestadoEnConversacion,
    candidatosEspera, repartir};
  raiz.Hilos = Hilos;
  if (typeof module === "object" && module.exports) module.exports = Hilos;
})(typeof globalThis !== "undefined" ? globalThis : this);
