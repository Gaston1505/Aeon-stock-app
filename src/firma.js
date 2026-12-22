import { ref, getBytes } from "firebase/storage";
import { storage } from "./firebase";

// La firma no va en public/ (cualquiera podría bajarla): vive en Storage y solo un admin puede
// leerla (ver storage.rules). Se usa getBytes, con la sesión del usuario, y no getDownloadURL,
// que devuelve un enlace que funciona sin iniciar sesión.
const RUTA_FIRMA = "privado/firma-gaston.png";
const ESPERA_MAXIMA_MS = 15000;

export class ErrorFirma extends Error {
  constructor(causa) {
    super("No se pudo cargar la firma, así que no se generó el documento. Revisá la conexión y probá de nuevo.");
    this.name = "ErrorFirma";
    this.cause = causa;
  }
}

let firmaEnMemoria = null;

// Si falla, tira ErrorFirma en vez de devolver null: un documento sin firma no tiene que salir
// sin que nadie se dé cuenta.
export function obtenerFirmaBytes() {
  if (!firmaEnMemoria) {
    let reloj;
    const espera = new Promise((_, reject) => {
      reloj = setTimeout(() => reject(new Error("Tiempo de espera agotado")), ESPERA_MAXIMA_MS);
    });
    const pedido = Promise.race([getBytes(ref(storage, RUTA_FIRMA)), espera])
      .then((buffer) => new Uint8Array(buffer))
      .catch((e) => {
        if (firmaEnMemoria === pedido) firmaEnMemoria = null;
        throw new ErrorFirma(e);
      })
      .finally(() => clearTimeout(reloj));
    firmaEnMemoria = pedido;
  }
  return firmaEnMemoria;
}

export function olvidarFirma() {
  firmaEnMemoria = null;
}

export function mensajeErrorDocumento(e, generico) {
  return e instanceof ErrorFirma ? e.message : generico;
}
