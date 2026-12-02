/* MIDOT Auto Signature - Outlook event-based add-in
 * Pilot: only explicitly listed users are modified.
 * Host this file over HTTPS at the same origin as runtime.html.
 */
(function () {
  "use strict";

  Office.onReady();
  console.info("[MIDOT] Runtime cargado");

  // ALLOWLIST: no signature is inserted for anyone not listed here.
  // Template values: "ambos", "reporte", "mindsafe".
  // For each new user, add an entry with their email and desired template.
  var USERS = {
  // Fase siguiente: estos perfiles se configuran aqui, pero requieren asignacion en M365.
  // template: null = inactivo hasta verificar identidad/correo corporativo.
  "leticia.cabrera@midot.com.mx": {
    template: "reporte",
    name: "LETICIA CABRERA",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "3314212737"
  },

  "susana.lechuga@midot.com.mx": {
    template: "reporte",
    name: "SUSANA LECHUGA",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "8112665578"
  },

  "lorena.parra@midot.com.mx": {
    template: "ambos",
    name: "LORENA PARRA",
    title: "TELEMEETING COORDINATOR LATAM",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5580223120"
  },

  "claudia.vazquez@midot.com.mx": {
    template: "ambos",
    name: "CLAUDIA VÁZQUEZ",
    title: "SALES SUPPORT SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5585801933"
  },

  "facturacion.cobranza@midot.com.mx": {
    template: "ambos",
    name: "ANGÉLICA MEJÍA",
    title: "BILLING AND COLLECTION SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "MÉXICO",
    phone: "5543939610"
  },

  // Pilotos adicionales Outlook clasico: conservar firma local Action1 durante pruebas.
  "victor.melgarejo@midot.com.mx": {
    template: "mindsafe",
    name: "VÍCTOR MELGAREJO",
    title: "KEY ACCOUNT MANAGER MINDSAFE",
    company: "MINDSAFE",
    region: "MÉXICO",
    phone: "5619989469"
  },

  "tereza.mayer@midot.com.mx": {
    template: "ambos",
    name: "TEREZA MAYER",
    title: "HEAD OF MARKETING & E-COMMERCE",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5579166324"
  },

  "lilith.sanchez@midot.com.mx": {
    template: "ambos",
    name: "LILITH SÁNCHEZ",
    title: "HEAD OF HUMAN RESOURCES LATAM",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5580576776"
  },

  "mariella.reyes@midot.com": {
    template: "reporte",
    name: "MARIELLA REYES",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "PERÚ",
    phone: "51 919292381"
  },

  "jean.macavilca@midot.com": {
    template: "ambos",
    name: "JEAN MACAVILCA",
    title: "TELEMEETING REPRESENTATIVE",
    company: "MIDOT-MINDSAFE",
    region: "PERÚ",
    phone: "51 908853270"
  },

  // Wave: Action1 users migrating to centralized automatic signature.
  "lina.marin@midot.com": {
    template: "reporte",
    name: "LINA MARÍN",
    title: "BUSINESS MANAGER COLOMBIA",
    company: "MIDOT",
    region: "COLOMBIA Y LATAM",
    phone: "57 3115316305"
  },

  "maria.illanes@midot.com": {
    template: "mindsafe",
    name: "FRANCISCA ILLANES",
    title: "KEY ACCOUNT MANAGER MINDSAFE",
    company: "MINDSAFE",
    region: "CHILE",
    phone: "56 946387381"
  },

  "jesus.argumedo@midot.com.mx": {
    template: "mindsafe",
    name: "JESÚS ARGUMEDO",
    title: "SR. CONSULTANT MINDSAFE",
    company: "MINDSAFE",
    region: "MÉXICO",
    phone: "5548480455"
  },

  "irais.meneses@midot.com.mx": {
    template: "ambos",
    name: "DALIA MENESES",
    title: "TELEMEETING REPRESENTATIVE",
    company: "MIDOT-MINDSAFE",
    region: "MÉXICO",
    phone: "5666784853"
  },

  "sonia.guzman@midot.com.mx": {
    template: "reporte",
    name: "SONIA GUZMÁN",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "5517628705"
  },

  "privacidad@midot.com.mx": {
    template: "ambos",
    name: "MIGUEL ÁNGEL SALINAS",
    title: "COLLECTION ASSISTANT ANALYST",
    company: "MIDOT-MINDSAFE",
    region: "MÉXICO",
    phone: "5561222553"
  },

  "mercedes.blas@midot.com": {
    template: "ambos",
    name: "MERCEDES BLAS",
    title: "ADMINISTRATIVE ASSISTANT",
    company: "MIDOT-MINDSAFE",
    region: "PERÚ",
    phone: "51 922849171"
  },

  "vanesa.munoz@midot.com": {
    template: "reporte",
    name: "VANESA MUÑOZ",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "COLOMBIA",
    phone: "57 3152576907"
  },

  "jaim.levi@midot.com": {
    template: "ambos",
    name: "JAIM LEVI",
    title: "BUSINESS INTELIGENCE SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "LATAM"
  },

  "alejandra.santamaria@midot.com.mx": {
    template: "reporte",
    name: "ALEJANDRA SANTAMARÍA",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "5524352496"
  },

  "victor.lopez@midot.com.mx": {
    template: "reporte",
    name: "VÍCTOR LÓPEZ",
    title: "ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "5538996467"
  },

  "jessica.gonzalez@midot.com.mx": {
    template: "reporte",
    name: "JESSICA GONZÁLEZ",
    title: "ACCOUNT MANAGER PYME",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "8122150360"
  },

  "norma.escudero@midot.com.mx": {
    template: "reporte",
    name: "NORMA ESCUDERO",
    title: "ACCOUNT MANAGER PYME",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "4422647042"
  },

  "paula.mesa@midot.com": {
    template: "reporte",
    name: "PAULA MESA",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "COLOMBIA",
    phone: "57 3183410684"
  },

  "juliana.gomez@midot.com": {
    template: "reporte",
    name: "JULIANA GÓMEZ",
    title: "KEY ACCOUNT MANAGER LATAM",
    company: "MIDOT",
    region: "LATAM",
    phone: "57 3123923924"
  },

  "jheymi@midot.com": {
    template: "ambos",
    name: "JHEYMI FERNÁNDEZ",
    title: "KEY ACCOUNT MANAGER MINDSAFE",
    company: "MIDOT-MINDSAFE",
    region: "PERÚ",
    phone: "51 908853185"
  },

  "natasha.antequera@midot.com": {
    template: "ambos",
    name: "NATASHA ANTEQUERA",
    title: "CUSTOMER ENABLEMENT LEAD",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "569 86763518"
  },

  "jesus.nava@midot.com.mx": {
    template: "ambos",
    name: "JESÚS NAVA",
    title: "HEAD OF FINANCE",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5513754419"
  },

  "fernanda.rodriguez@midot.com.mx": {
    template: "ambos",
    name: "FERNANDA RODRÍGUEZ",
    title: "CUSTOMER SUCCESS MANAGER",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5523880742"
  },

  "maria.reynoso@midot.com.mx": {
    template: "ambos",
    name: "MARÍA REYNOSO",
    title: "TRAINING SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5518939379"
  },

  "andrea.montano@midot.com.mx": {
    template: "ambos",
    name: "ANDREA MONTAÑO",
    title: "TELEMEETING REPRESENTATIVE",
    company: "MIDOT-MINDSAFE",
    region: "MÉXICO",
    phone: "5554192299"
  },

  "alfonso.valdivia@midot.com": {
    template: "ambos",
    name: "ALFONSO VALDIVIA",
    title: "PROJECT MANAGER",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "51 984185404"
  },

  "cuentasporpagar@midot.com.mx": {
    template: "ambos",
    name: "SOFÍA DE LA ROSA",
    title: "BECARIA FINANZAS",
    company: "MIDOT-MINDSAFE",
    region: "MÉXICO"
  },

  "marco.miranda@midot.com.mx": {
    template: "mindsafe",
    name: "MARCO MIRANDA",
    title: "MARKETING SPECIALIST MINDSAFE",
    company: "MINDSAFE",
    region: "LATAM",
    phone: "5543451804"
  },

  "irais.ortiz@midot.com.mx": {
    template: "mindsafe",
    name: "IRAIS ORTIZ",
    title: "INDUSTRIAL SAFETY SR CONSULTANT",
    company: "MINDSAFE",
    region: "MÉXICO",
    phone: "5619938508"
  },

  "fabian.agudelo@midot.com": {
    template: "mindsafe",
    name: "FABIÁN AGUDELO",
    title: "KEY ACCOUNT MANAGER MINDSAFE",
    company: "MINDSAFE",
    region: "COLOMBIA",
    phone: "57 3102090320"
  },

  "jorge.bustillos@midot.com": {
    template: "mindsafe",
    name: "JORGE BUSTILLOS",
    title: "INDUSTRIAL SAFETY SR CONSULTANT",
    company: "MINDSAFE",
    region: "LATAM",
    phone: "51 959894575"
  },

  "cesar.perez@midot.com.mx": {
    template: "mindsafe",
    name: "CÉSAR PÉREZ",
    title: "INDUSTRIAL SAFETY SR CONSULTANT",
    company: "MINDSAFE",
    region: "MÉXICO"
  },

  "javier.ortiz@midot.com": {
    template: "mindsafe",
    name: "JAVIER ORTIZ",
    title: "HEAD OF SAFETY CONSULTING",
    company: "MINDSAFE",
    region: "LATAM"
  },

   "ariana.sanchez@midot.com.mx": {
    template: "reporte",
    name: "ARIANA SÁNCHEZ",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "5541902351"
  },

   "pricila.alcala@midot.com.mx": {
    template: "reporte",
    name: "PRICILA ALCALÁ",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "5560527645"
  },

   "zully.sanchez@midot.com.mx": {
    template: "reporte",
    name: "ZULLY SÁNCHEZ",
    title: "KEY ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "9991753267"
  },

   "adrian.torres@midot.com": {
    template: "ambos",
    name: "ADRIAN TORRES",
    title: "IT LATAM",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5554315428"
  },

    
   "jimena.sandoval@midot.com.mx": {
    template: "ambos",
    name: "JIMENA RAMÍREZ SANDOVAL",
    title: "SUPPORT SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5539503816"
  },


    
   "catalina.pemberty@midot.com": {
    template: "ambos",
    name: "CATALINA PEMBERTY",
    title: "SUPPORT SPECIALIST",
    company: "MIDOT",
    region: "COLOMBIA",
    phone: "57 3183434714"
  },

   // Eliana: BU sin definir; no insertar firma hasta confirmar plantilla.
   "eliana.velez@midot.com": {
    template: "ambos",
    name: "ELIANA VÉLEZ",
    title: "ADMINISTRATIVE ASSISTANT",
    company: "MIDOT",
    region: "COLOMBIA",
    phone: "57 3103776729"
  },

   "jackelyne.leon@midot.com": {
    template: "mindsafe",
    name: "JACKELYNE LEÓN PALOMINO",
    title: "SALES MANAGER MINDSAFE",
    company: "MINDSAFE",
    region: "PERÚ",
    phone: "51 959895539"
  },

 
   "marelynduarte@midot.com.mx": {
    template: "ambos",
    name: "MARELYN GONZÁLEZ",
    title: "TRAINING SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5579337935"
  },

   "cristina.carreon@midot.com.mx": {
    template: "ambos",
    name: "CRISTINA CARREÓN",
    title: "TRAINING SPECIALIST",
    company: "MIDOT-MINDSAFE",
    region: "LATAM",
    phone: "5545751823"
  },

   "gabriel.hernandez@midot.com.mx": {
    template: "reporte",
    name: "GABRIEL HERNANDEZ",
    title: "ACCOUNT MANAGER",
    company: "MIDOT",
    region: "MÉXICO",
    phone: "4421425417"
  },

   "carlos.giraldo@midot.com": {
    template: "reporte",
    name: "CARLOS GIRALDO",
    title: "SALES MANAGER ENTERPRISE",
    company: "MIDOT",
    region: "PERÚ",
    phone: "51 993832159"
  },
  
   "malory.zuluaga@midot.com": {
    template: "reporte",
    name: "MALORY ZULUAGA",
    title: "KEY ACCOUNT MANAGER LATAM",
    company: "MIDOT",
    region: "LATAM",
    phone: "+57 3182623959"
  },

  "giorgio.dacol@midot.com": {
    template: "reporte",
    name: "GIORGIO DA COL",
    title: "MARKETING SPECIALIST ENTERPRISE",
    company: "MIDOT",
    region: "LATAM",
    phone: "5512566353"
  },

  "paola.uribe@midot.com": {
    template: "reporte",
    name: "Paola Uribe Gómez",
    title: "Head of Sales Enterprise & CX LATAM",
    phone: "(+52) 5580223418",
    web: "www.midot.com",
    contactStyle: "english"
  },

  "lorena.mercado@midot.com.mx": {
    template: "mindsafe",
    name: "LORENA MERCADO",
    title: "HEAD OF SALES MINDSAFE LATAM",
    company: "MINDSAFE",
    region: "LATAM",
    phone: "5515255027"
  }
};

  var BANNERS = {
    reporte: {
      image: "https://raw.githubusercontent.com/442qbgyj87-arch/midot-assets/main/firma%20reporte%20midot%202026.png",
      url: "https://midot.com/latam/landpage/descarga-2/",
      alt: "Reporte MIDOT 2026"
    },
    mindsafe: {
      image: "https://raw.githubusercontent.com/442qbgyj87-arch/midot-assets/main/Perfiles%20y%20comportamiento%20humano_%20seguridad%20industrial.png",
      url: "https://mindsafemidot.com/landpage/descarga-reporte-1/",
      alt: "MindSafe - Seguridad industrial"
    }
  };

  function escapeHtml(value) {
    return String(value == null ? "" : value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function renderBanner(banner) {
    return '<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="520">' +
      '<tr><td><a href="' + escapeHtml(banner.url) + '">' +
      '<img src="' + escapeHtml(banner.image) + '" alt="' + escapeHtml(banner.alt) +
      '" width="520" border="0"></a></td></tr></table>';
  }

  function renderSignature(email, user) {
  var profile = Office.context.mailbox.userProfile;
  var name = user.name ||
    (profile && profile.displayName) || email;

  // Paola has a separately approved, customized signature. Preserve its casing.
  // Uppercase visible signature text only; never uppercase link targets or user data.
  var uppercaseVisibleText = email !== "paola.uribe@midot.com";
  function displayText(value) {
    return escapeHtml(uppercaseVisibleText ? String(value == null ? "" : value).toUpperCase() : value);
  }

  var html =
    '<table role="presentation" border="0" cellpadding="0" cellspacing="0">' +

    '<tr><td><font face="Arial" color="#242424" size="3"><b>' +
    displayText(name) +
    '</b></font></td></tr>' +

    (user.title ?
      '<tr><td><font face="Arial" size="2">' +
      displayText(user.title) +
      '</font></td></tr>' : '') +

    (user.company ?
      '<tr><td><font face="Arial" size="2">' +
      displayText(user.company) +
      '</font></td></tr>' : '') +

    (user.region ?
      '<tr><td><font face="Arial" size="2">' +
      displayText(user.region) +
      '</font></td></tr>' : '') +

    
(user.phone ?
  '<tr><td><font face="Arial" size="2">' +
  displayText(user.contactStyle === "english" ? "Mobile: " : "Cel.: ") +
  displayText(user.phone) +
  '</font></td></tr>' : '') +


   
'<tr><td><font face="Arial" size="2">' +
displayText(user.contactStyle === "english" ? "E-mail: " : "") +
'<a href="mailto:' + escapeHtml(email) + '">' +
escapeHtml(email) +
'</a></font></td></tr>' +

(user.web ?
  '<tr><td><font face="Arial" size="2">' + displayText("Web: ") +
  '<a href="https://' + escapeHtml(user.web) + '">' +
  displayText(user.web) +
  '</a></font></td></tr>' : '') +

'</table>';


  if (user.template === "ambos" ||
      user.template === "reporte") {
    html += renderBanner(BANNERS.reporte);
  }

  if (user.template === "ambos" ||
      user.template === "mindsafe") {
    html += renderBanner(BANNERS.mindsafe);
  }

  return html;
}


  function setMidotSignature(event) {
    var completed = false;
    function finish() {
      if (!completed) {
        completed = true;
        event.completed();
      }
    }
    try {
      if (!Office.context || !Office.context.mailbox || !Office.context.mailbox.item) {
        finish();
        return;
      }
      if (!Office.context.requirements.isSetSupported("Mailbox", "1.10")) {
        finish();
        return;
      }
      var profile = Office.context.mailbox.userProfile;
      var email = (profile && profile.emailAddress ? profile.emailAddress : "").trim().toLowerCase();
      var user = USERS[email];
      if (!user || ["ambos", "reporte", "mindsafe"].indexOf(user.template) < 0) {
        // Important: no changes for users not assigned to pilot/rollout.
        finish();
        return;
      }
      var item = Office.context.mailbox.item;
      var html = renderSignature(email, user);
      if (html.length > 30000) {
        console.error("MIDOT signature exceeds Outlook's 30,000-character limit.");
        finish();
        return;
      }
      // Avoid changing a text-only message: setSignatureAsync(HTML) would fail.
      item.body.getTypeAsync(function (typeResult) {
        if (typeResult.status !== Office.AsyncResultStatus.Succeeded ||
            typeResult.value !== Office.CoercionType.Html) {
          console.warn("MIDOT signature not inserted: the message body is not HTML.");
          finish();
          return;
        }
        try {
          // This API adds a signature or replaces a recognized existing signature.
          // It does NOT change the tenant roaming-signature configuration.
          item.body.setSignatureAsync(
            html,
            { coercionType: Office.CoercionType.Html },
            function (result) {
              if (result.status !== Office.AsyncResultStatus.Succeeded) {
                console.error("MIDOT setSignatureAsync error:", result.error && result.error.message);
              }
              finish();
            }
          );
        } catch (err) {
          console.error("MIDOT signature operation failed:", err);
          finish();
        }
      });
    } catch (err) {
      console.error("MIDOT event handler failed:", err);
      finish();
    }
  }

  // Required by Outlook event-based activation; do not wrap in Office.onReady().
  Office.actions.associate("setMidotSignature", setMidotSignature);
})();
