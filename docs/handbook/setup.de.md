---
title: Einrichtung
order: 10
---

# Einrichtung

## CiviCRM, einmalig

1. Aktivieren Sie `authx`, `keyring` und diese Extension.
2. Geben Sie anonymen Besuchern die Berechtigung **Access Outlook 365 pages**. Outlook lädt die Bereiche des Add-ins ohne CiviCRM-Sitzung.
    - Standalone: die Rolle **Everyone, including anonymous users**.
    - WordPress: **Anonymous User**.
    - Drupal: sowohl **Anonymous User** als auch **Authenticated User**.
3. Lassen Sie die authx-Einstellungen auf ihren Standardwerten: `authx_guards` enthält `perm`, und `authx_xheader_cred` enthält `api_key`.

## Ein Token für jeden Benutzer

Beim Aktivieren dieser Extension legt sie in Keyring das Berechtigungsprofil **Outlook 365** mit den Berechtigungen unter [Token-Scope](reference.md#token-scope) an. Unter **[Administer → Keyring → Permission profiles](civicrm:civicrm/admin/keyring/profiles)** lässt es sich prüfen oder anpassen.

Jede Person, die das Add-in nutzt, braucht ein eigenes keyring-Token mit diesem Profil. In Standalone stellen Benutzer eigene Tokens unter **[My Account → API tokens](civicrm:civicrm/my-account/api-tokens)** aus; Administratoren verwalten die Tokens anderer Benutzer über **User Accounts** (Zeilenmenü **☰ ▾ → API tokens**). Bei einer CMS-Integration werden Tokens im Reiter **API tokens** des Kontakts ausgestellt. Das Token wird einmal angezeigt, beim Ausstellen; ein verlorenes Token wird ersetzt, nie wiederhergestellt. Übergeben Sie es auf einem Weg, der es nicht aufbewahrt.

Zusätzlich braucht der Kontakt über seine Rolle die Berechtigung **authenticate with api key**, weil das Add-in keinen Site-Key sendet.

Ein Token gehört zu genau einer Person: Alles, was das Add-in tut, wird als Handlung dieses Kontakts erfasst, und das Token lässt sich einzeln widerrufen.

## Das Manifest

Öffnen Sie in CiviCRM **[Administer → Download Outlook 365 Manifest.xml](civicrm:civicrm/outlook365/manifest.xml)** und speichern Sie die Datei `manifest.xml`. Mit ihr wird das Add-in in Outlook installiert. Das Add-in trägt den Namen des Kontakts Ihrer eigenen Organisation in CiviCRM, und das Manifest verweist Outlook auf die URL Ihrer Website; laden Sie es also von der Website herunter, mit der das Add-in sprechen soll.

## Das Add-in einrichten

Es gibt zwei Wege. Microsoft ändert seine Verwaltungsseiten häufig, die Bezeichnungen können daher leicht abweichen.

### Für die ganze Organisation

1. Öffnen Sie das Microsoft 365 Admin Center.
2. Gehen Sie zu **Einstellungen → Integrierte Apps** und öffnen Sie die Seite der Add-ins.
3. Wählen Sie **Add-In bereitstellen**, dann **Benutzerdefinierte Apps hochladen**.
4. Laden Sie `manifest.xml` hoch, legen Sie fest, wer das Add-in bekommt, und stellen Sie es bereit.

### Für einen Benutzer

1. Öffnen Sie in Outlook eine Mail oder beginnen Sie eine neue.
2. Öffnen Sie das Menü **…** und wählen Sie **Add-Ins abrufen**.
3. Wählen Sie unter **Meine Add-Ins** den Punkt **Benutzerdefiniertes Add-In hinzufügen → Aus Datei hinzufügen** und wählen Sie `manifest.xml`.
4. Bestätigen Sie die Installation.

## Erste Verwendung

Jeder Benutzer richtet das Add-in einmal ein:

1. Öffnen Sie in Outlook eine Mail oder beginnen Sie eine neue.
2. Öffnen Sie das Menü **…** und wählen Sie das Add-in, erkennbar am CiviCRM-Logo und am Namen Ihrer Organisation.
3. Wählen Sie im Bereich **Settings**.
4. Tragen Sie **CiviCRM Site URL** und **CiviCRM API token (keyring)** ein und wählen Sie **Save**.

Die Website-URL ist die Basisadresse der Website, zum Beispiel `https://crm.example.org`, keine Seite darunter. Es muss dieselbe Website sein, die die Bereiche des Add-ins ausliefert: Das Token steht in einem Request-Header, und ein Aufruf an eine andere Website bräuchte eine Cross-Origin-Vorabanfrage, die CiviCRM nicht beantwortet.

Outlook ruft die Website vom Gerät des Benutzers aus auf. Ist die Website nur über ein VPN oder ein anderes privates Netz erreichbar, funktioniert das Add-in nur, solange das Gerät damit verbunden ist; sonst bleibt sein Bereich leer oder zeigt einen Fehler.

Um die URL später zu ändern, öffnen Sie wieder **Settings**. Bleibt das Token-Feld leer, behält das Add-in das gespeicherte Token, solange die Website-URL gleich bleibt.

## Umstieg von der Original-Extension oder Umzug der Website

Das Add-in behält die Website-URL und das Token, mit denen es eingerichtet wurde. Zwei Änderungen verlangen eine neue Einrichtung.

**Von der Original-Extension (Version 2.x).** API-Schlüssel und Site-Key werden nicht mehr verwendet, und die Website-URL ist jetzt die Basisadresse der Website statt ihres AJAX-Endpunkts. Laden Sie das Manifest neu herunter und stellen Sie es wie unter [Das Add-in einrichten](#das-add-in-einrichten) beschrieben bereit, denn Version 3.0 hat es geändert. Danach stellt jeder Benutzer ein keyring-Token aus, wie unter [Ein Token für jeden Benutzer](#ein-token-für-jeden-benutzer) beschrieben, und trägt Basisadresse und Token unter **Settings** ein.

**Die Website zieht auf eine neue Adresse um.** Das Manifest verweist Outlook auf die alte Adresse. Entfernen Sie das Add-in, laden Sie das Manifest von der neuen Website herunter und stellen Sie es erneut bereit. Danach trägt jeder Benutzer unter **Settings** die neue Adresse ein; eine geänderte Website-URL verlangt ein neues Token, ausgestellt auf der neuen Website.
