# Noodverlichting controle

Een app voor de ploeg om noodverlichting te controleren: per lamp **groen** of **rood**, met foto, opmerking, naam en datum. De gegevens komen in een Google Sheet. De app werkt ook zonder bereik en verstuurt alles zodra er weer verbinding is.

- `index.html`: de app (draait op GitHub Pages)
- `sw.js` en `manifest.webmanifest`: offline gebruik en "Zet op beginscherm"
- `config.js`: de link naar de Google Sheet
- `apps-script/Code.gs`: de koppeling met de Google Sheet

## Installeren

1. **Google Sheet:** maak een nieuwe Google Sheet aan, bv. "Noodverlichting".
2. **Script:** in de Sheet ga je naar *Extensies → Apps Script*. Wis wat er staat en plak de inhoud van `apps-script/Code.gs`. Zet bovenaan je eigen pincode (`const PIN = '...'`) en sla op.
3. **Publiceren:** klik op *Implementeren → Nieuwe implementatie → Web-app*.
   - Uitvoeren als: **Ik**
   - Wie heeft toegang: **Iedereen**
   - Geef toestemming wanneer Google erom vraagt.
   - Kopieer de **Web-app-URL**. Die eindigt op `/exec`.
4. **Koppelen:** zet die URL in `config.js`.
5. **GitHub Pages:** ga in deze repo naar *Settings → Pages* en kies bij Branch `main` met map `/ (root)`. De app staat daarna op `https://crazygaming205.github.io/Noodverlichting-/`.

Bij de eerste keer openen worden de tabbladen *Lampen*, *Historiek* en *Instellingen* automatisch aangemaakt, met de lampen die al ingevoerd waren. Foto's komen in de Drive-map "Noodverlichting foto's".

## Gebruik

- Open de link op je gsm, vul je naam en de pincode in, en kies *Deel → Zet op beginscherm*.
- Zonder bereik blijven controles op de gsm bewaard ("● niet verstuurd"). Ze worden automatisch verstuurd zodra er wifi of 4G is.
- Pincode wijzigen: pas `PIN` aan in het script en kies *Implementeren → Implementaties beheren → bewerken → Nieuwe versie*.
