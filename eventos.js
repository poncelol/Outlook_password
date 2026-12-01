// Eventos del complemento "Contraseña de envío".
// Regla: cada evento SIEMPRE termina (event.completed) aunque algo falle o tarde,
// para que Outlook nunca se quede "procesando el mensaje".

var CLAVE_LOCAL = "contrasena_envio_hasta";   // la escribe el panel al desbloquear
var ESPERA_MS = 3000;

// Diagnóstico: guarda los últimos pasos para verlos desde el panel.
function anotar(texto) {
  try {
    var log = JSON.parse(localStorage.getItem("contrasena_diag") || "[]");
    log.push(new Date().toLocaleTimeString() + "  " + texto);
    localStorage.setItem("contrasena_diag", JSON.stringify(log.slice(-25)));
  } catch (e) { }
}
window.addEventListener && window.addEventListener("error", function (e) {
  anotar("ERROR JS: " + e.message + " (línea " + e.lineno + ")");
});
anotar("eventos.js cargado; Office=" + (typeof Office) +
       ", actions=" + (typeof Office !== "undefined" && Office.actions ? "sí" : "no"));

function desbloqueoLocal() {
  try {
    var hasta = parseInt(localStorage.getItem(CLAVE_LOCAL) || "0", 10);
    return hasta > Date.now();
  } catch (e) {
    return false;
  }
}

function olvidarDesbloqueo() {
  try { localStorage.removeItem(CLAVE_LOCAL); } catch (e) { }
}

// Al abrir un correo nuevo (o responder / reenviar): barra con el botón "Escribir contraseña".
function onNewMessageComposeHandler(event) {
  anotar("Correo nuevo: evento recibido");
  var listo = false;
  function fin(r) {
    if (listo) return;
    listo = true;
    anotar("Correo nuevo: barra " + (r && r.status ? r.status + (r.error ? " " + r.error.message : "") : "por tiempo"));
    event.completed();
  }
  setTimeout(fin, ESPERA_MS);
  try {
    Office.context.mailbox.item.notificationMessages.addAsync("bloqueo", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: "🔒 Este correo necesita contraseña para enviarse.",
      icon: "Icono.16",
      actions: [{
        actionText: "Escribir contraseña",
        actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
        commandId: "botonContrasena",
        contextData: "{}"
      }]
    }, fin);
  } catch (e) {
    anotar("Correo nuevo: excepción " + e.message);
    fin();
  }
}

// Al dar "Enviar": deja salir el correo solo si fue desbloqueado con la contraseña.
function onMessageSendHandler(event) {
  anotar("Enviar: evento recibido");
  var listo = false;

  function decidir(desbloqueado, origen) {
    if (listo) return;
    listo = true;
    anotar("Enviar: decisión por " + origen + " -> " + (desbloqueado ? "PERMITIR" : "BLOQUEAR"));
    if (desbloqueado) {
      olvidarDesbloqueo();               // un desbloqueo = un envío
      event.completed({ allowEvent: true });
      anotar("Enviar: completed(permitir) llamado");
      return;
    }
    var msg = "Este correo necesita contraseña para enviarse. " +
              "Da clic en «Escribir contraseña», desbloquéalo y vuelve a dar Enviar.";
    try {
      event.completed({ allowEvent: false, errorMessage: msg,
                        cancelLabel: "Escribir contraseña", commandId: "botonContrasena" });
      anotar("Enviar: completed(bloquear con botón) llamado");
    } catch (e) {
      anotar("Enviar: completed con botón falló: " + e.message);
      event.completed({ allowEvent: false,
                        errorMessage: msg.replace("Da clic en «Escribir contraseña»",
                                                  "Abre el botón «Contraseña» de la cinta") });
      anotar("Enviar: completed(bloquear simple) llamado");
    }
  }

  setTimeout(function () { decidir(desbloqueoLocal(), "tiempo"); }, ESPERA_MS);
  try {
    Office.context.mailbox.item.sessionData.getAsync("desbloqueado", function (r) {
      anotar("Enviar: sessionData " + (r ? r.status + " valor=" + r.value : "sin respuesta"));
      var porCorreo = r && r.status === Office.AsyncResultStatus.Succeeded && r.value === "si";
      decidir(porCorreo || desbloqueoLocal(), "sessionData");
    });
  } catch (e) {
    anotar("Enviar: sessionData excepción " + e.message);
    decidir(desbloqueoLocal(), "excepción");
  }
}

// Avisa a Outlook que el complemento ya está listo para recibir eventos.
var mensajes = 0;
window.addEventListener("message", function (e) {
  mensajes++;
  if (mensajes <= 3) anotar("mensaje de " + e.origin + " (#" + mensajes + ")");
});
window.addEventListener("unhandledrejection", function (e) {
  anotar("PROMESA RECHAZADA: " + (e.reason && e.reason.message || e.reason));
});
setTimeout(function () { anotar("a los 5s: mensajes recibidos=" + mensajes); }, 5000);
try {
  Office.onReady(function (info) {
    anotar("onReady OK");
    try { anotar("host=" + info.host + " plataforma=" + info.platform); } catch (e) { }
  });
  anotar("onReady registrado");
} catch (e) {
  anotar("onReady FALLÓ: " + e.message);
}

try {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
  anotar("associate OK");
} catch (e) {
  anotar("associate FALLÓ: " + e.message);
}
