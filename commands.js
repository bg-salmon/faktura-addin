// Faktura-tekst: Outlook-tilføjelsesprogram (afløser for VBA-makroen "Invoice")

var EMNE = "Faktura/Invoice/Rechnung";

function fakturaTekster(navn) {
  // Hvis filnavnet ikke kendes (ældre Outlook), udelades det fra teksten
  var n = navn ? " '" + navn + "'" : "";
  var nr = navn ? " nr '" + navn + "'" : "";
  return [
    "Vedhæftet original faktura" + n + ", venligst udskriv til Deres Bogholderi. Der vil ikke blive fremsendt faktura pr. post.",
    "Attached original invoice" + n + ", please print for your Bookkeeping. There will not be sent an invoice by post.",
    "Anbei Originalrechnung" + n + ", bitte für Ihre Buchhaltung ausdrucken. Es wird keine Rechnung per Post geschickt.",
    "Vous trouverez ci joint notre facture originale" + nr + " que nous vous invitons à imprimer et enregistrer en comptabilité. Il ne vous sera pas adressé de facture par voie postale.",
    "W załączniku oryginalna faktura" + n + ", proszę wydrukować dla celów księgowych. Faktura nie zostanie wysłana tradycyjną pocztą."
  ];
}

function escapeHtml(s) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function besked(item, tekst, type) {
  item.notificationMessages.replaceAsync("fakturaInfo", {
    type: type || Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: tekst.substring(0, 150),
    icon: "Icon.16",
    persistent: false
  });
}

function indsaetTekst(item, navn, event) {
  item.subject.setAsync(EMNE, function () {
    item.body.getTypeAsync(function (typeRes) {
      var erHtml = typeRes.status === Office.AsyncResultStatus.Succeeded &&
                   typeRes.value === Office.CoercionType.Html;
      var linjer = fakturaTekster(navn);
      var data, coercion;
      if (erHtml) {
        data = linjer.map(function (l) { return escapeHtml(l); }).join("<br><br>") + "<br><br>";
        coercion = Office.CoercionType.Html;
      } else {
        data = linjer.join("\n\n") + "\n\n";
        coercion = Office.CoercionType.Text;
      }

      item.body.setSelectedDataAsync(data, { coercionType: coercion }, function (setRes) {
        if (setRes.status !== Office.AsyncResultStatus.Succeeded) {
          besked(item, "Kunne ikke indsætte teksten: " + setRes.error.message,
            Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage);
        }
        event.completed();
      });
    });
  });
}

function indsaetFaktura(event) {
  var item = Office.context.mailbox.item;

  // Ældre Outlook (før Mailbox 1.8) kan ikke læse vedhæftninger i en ny mail
  if (typeof item.getAttachmentsAsync !== "function") {
    indsaetTekst(item, "", event);
    return;
  }

  item.getAttachmentsAsync(function (res) {
    if (res.status !== Office.AsyncResultStatus.Succeeded) {
      besked(item, "Kunne ikke læse vedhæftede filer: " + res.error.message,
        Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage);
      event.completed();
      return;
    }

    var filer = res.value.filter(function (a) { return !a.isInline; });
    if (filer.length === 0) {
      besked(item, "Vedhæft fakturaen først, og klik så på Faktura-tekst igen.",
        Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage);
      event.completed();
      return;
    }

    indsaetTekst(item, filer[0].name, event);
  });
}

Office.onReady(function () {});

// Gør funktionen tilgængelig for knappen (både nyt og klassisk Outlook)
if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
  Office.actions.associate("indsaetFaktura", indsaetFaktura);
}
window.indsaetFaktura = indsaetFaktura;
