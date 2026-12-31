/* UI translations: SK (default), CZ, EN (American English). Plain script, defines window.I18N and window.t(). */
(function () {
  const LANGS = [
    { code: 'sk', short: 'SK', name: 'SK – Slovenčina', locale: 'sk-SK' },
    { code: 'cs', short: 'CZ', name: 'CZ – Čeština', locale: 'cs-CZ' },
    { code: 'en', short: 'EN', name: 'EN – American English', locale: 'en-US' }
  ];
  /* order of values in each entry: [sk, cs, en] */
  const D = {
    err: ['Chyba: ', 'Chyba: ', 'Error: '],
    demoBanner: ['DEMO REŽIM – nič sa neodosiela do SharePointu; súbory zostávajú iba v tomto prehliadači (config.jsonc: demo.enabled).', 'DEMO REŽIM – nic se neodesílá do SharePointu; soubory zůstávají pouze v tomto prohlížeči (config.jsonc: demo.enabled).', 'DEMO MODE – nothing is sent to SharePoint; files stay in this browser only (config.jsonc: demo.enabled).'],
    notConfigured: ['Nenakonfigurované: nastavte azure.clientId / tenantId a SharePoint site v config.jsonc.', 'Nenakonfigurováno: nastavte azure.clientId / tenantId a SharePoint site v config.jsonc.', 'Not configured: set azure.clientId / tenantId and the SharePoint site in config.jsonc.'],
    signInFailed: ['Prihlásenie zlyhalo: {m}', 'Přihlášení selhalo: {m}', 'Sign-in failed: {m}'],
    signIn: ['Prihlásiť', 'Přihlásit', 'Sign in'],
    signOut: ['Odhlásiť', 'Odhlásit', 'Sign out'],
    offlineSignIn: ['Ste offline. Prihláste sa po pripojení.', 'Jste offline. Přihlaste se po připojení.', 'You are offline. Sign in when connected.'],
    signInRequired: ['Vyžaduje sa prihlásenie', 'Vyžaduje se přihlášení', 'Sign in required'],
    signInToUpload: ['Prihláste sa na nahratie {n} súborov vo fronte.', 'Přihlaste se pro nahrání {n} souborů ve frontě.', 'Sign in to upload {n} queued file(s).'],
    sessionExpiredQueue: ['Relácia vypršala – prihláste sa znova a nahrávanie bude pokračovať. Súbory sú bezpečne vo fronte.', 'Relace vypršela – přihlaste se znovu a nahrávání bude pokračovat. Soubory jsou v bezpečí ve frontě.', 'Session expired - sign in again to continue uploading. Your files are safe in the queue.'],
    storedDemo: ['Súbory uložené v demo úložisku: {n}', 'Soubory uložené v demo úložišti: {n}', '{n} file(s) stored in demo storage'],
    uploaded: ['Súbory nahrané do SharePointu: {n}', 'Soubory nahrané do SharePointu: {n}', '{n} file(s) uploaded to SharePoint'],
    nFiles: ['Súborov: {n}', 'Souborů: {n}', '{n} file(s)'],
    qError: ['Chyba: {m}', 'Chyba: {m}', 'Error: {m}'],
    qUploading: ['Nahrávanie…', 'Nahrávání…', 'Uploading…'],
    qWaiting: ['Čaká na nahratie', 'Čeká na nahrání', 'Waiting for upload'],
    remove: ['Odstrániť', 'Odstranit', 'Remove'],
    typeChoose: ['- vyberte -', '- vyberte -', '- choose -'],
    typeAny: ['Všetky', 'Všechny', 'Any'],
    typeSelect: ['- vyberte typ -', '- vyberte typ -', '- select type -'],
    tooLarge: ['{name}: väčší ako {mb} MB', '{name}: větší než {mb} MB', '{name}: larger than {mb} MB'],
    L_vin: ['VIN', 'VIN', 'VIN'],
    L_plate: ['ŠPZ', 'SPZ', 'Car plate'],
    L_serviceOrder: ['Číslo servisnej zákazky', 'Číslo servisní zakázky', 'Service order number'],
    L_serviceOrderDate: ['Dátum servisnej zákazky', 'Datum servisní zakázky', 'Service order date'],
    chipSo: ['ZÁK', 'ZAK', 'SO'],
    chipPlate: ['ŠPZ', 'SPZ', 'Plate'],
    reqField: ['{label} je povinné.', '{label} je povinné.', '{label} is required.'],
    reqAny: ['Vyplňte aspoň jedno z: {list}.', 'Vyplňte alespoň jedno z: {list}.', 'Fill at least one of: {list}.'],
    addFile: ['Pridajte aspoň jeden súbor.', 'Přidejte alespoň jeden soubor.', 'Add at least one file.'],
    selTypeAll: ['Vyberte typ každého súboru.', 'Vyberte typ každého souboru.', 'Select the type of every file.'],
    vinHint: ['Skontrolujte VIN ({n} znakov; očakávaný formát {re})', 'Zkontrolujte VIN ({n} znaků; očekávaný formát {re})', 'Check the VIN ({n} characters; expected format {re})'],
    savedUploading: ['Uložené súbory: {n} – nahrávam…', 'Uložené soubory: {n} – nahrávám…', '{n} file(s) saved - uploading…'],
    savedQueue: ['Súbory uložené do fronty: {n} – nahrajú sa po pripojení a prihlásení', 'Soubory uložené do fronty: {n} – nahrají se po připojení a přihlášení', '{n} file(s) saved in queue - will upload when online and signed in'],
    saveFail: ['Nepodarilo sa uložiť lokálne: {m}', 'Nepodařilo se uložit lokálně: {m}', 'Could not save locally: {m}'],
    cannotLoad: ['Nemožno načítať {src} (otvorte aplikáciu raz online)', 'Nelze načíst {src} (otevřete aplikaci jednou online)', 'Cannot load {src} (open the app once while online)'],
    lookingPlate: ['Hľadám {label}… ŠPZ {k}/{n}', 'Hledám {label}… SPZ {k}/{n}', 'Looking for {label}… plate {k}/{n}'],
    lookingGeneric: ['Hľadám {label}… {i}/{n}', 'Hledám {label}… {i}/{n}', 'Looking for {label}… {i}/{n}'],
    readingAll: ['Čítam všetok text na obrázku (OCR)…', 'Čtu veškerý text na obrázku (OCR)…', 'Reading all text in the picture (OCR)…'],
    chooseVal: ['Vyberte: {label}', 'Vyberte: {label}', 'Choose {label}'],
    ocrNote: ['Rozpoznané OCR – skontrolujte hodnotu', 'Rozpoznáno OCR – zkontrolujte hodnotu', 'Recognised by OCR - please check the value'],
    codeScanned: ['Kód naskenovaný', 'Kód naskenován', 'Code scanned'],
    nothingRecog: ['Nič sa nerozpoznalo – zadajte hodnotu ručne', 'Nic se nerozpoznalo – zadejte hodnotu ručně', 'Nothing recognised - enter the value manually'],
    pickText: ['Nenašiel sa vzor pre {label} – vyberte text', 'Nenašel se vzor pro {label} – vyberte text', 'No {label} pattern found - pick text'],
    readingPic: ['Čítam obrázok…', 'Čtu obrázek…', 'Reading picture…'],
    noCode: ['Kód sa nenašiel', 'Kód nenalezen', 'No code found'],
    searchingPic: ['Hľadám {label} na obrázku…', 'Hledám {label} na obrázku…', 'Searching the picture for {label}…'],
    dateTaken: ['Dátum prevzatý z obrázka – skontrolujte ho', 'Datum převzat z obrázku – zkontrolujte jej', 'Date taken from the picture - please check it'],
    recogFail: ['Rozpoznanie zlyhalo: {m}', 'Rozpoznání selhalo: {m}', 'Recognition failed: {m}'],
    pointCam: ['Namierte kameru na vozidlo', 'Namiřte kameru na vozidlo', 'Point the camera at the vehicle'],
    noCamApi: ['Kamera nie je dostupná (vyžaduje sa HTTPS)', 'Kamera není dostupná (vyžaduje se HTTPS)', 'Camera API not available (HTTPS required)'],
    lookingFor: ['Hľadám: {list}', 'Hledám: {list}', 'Looking for {list}'],
    scanningCode: ['Skenujem kód…', 'Skenuji kód…', 'Scanning for a code…'],
    recogAuto: ['{label} rozpoznané automaticky – skontrolujte', '{label} rozpoznáno automaticky – zkontrolujte', '{label} recognised automatically - please check'],
    liveUnavail: ['Živé skenovanie nie je dostupné: {m}. Použite obrázok (OCR) alebo zadajte hodnotu ručne.', 'Živé skenování není dostupné: {m}. Použijte obrázek (OCR) nebo zadejte hodnotu ručně.', 'Live scan unavailable: {m}. Use a picture (OCR) or type the value.'],
    camNotReady: ['Kamera nie je pripravená', 'Kamera není připravena', 'Camera not ready'],
    searchNeed: ['Zadajte aspoň jedno kritérium vyhľadávania.', 'Zadejte alespoň jedno kritérium vyhledávání.', 'Enter at least one search criterion.'],
    searchOnline: ['Vyhľadávanie je dostupné iba online.', 'Vyhledávání je dostupné pouze online.', 'Search is available only when online.'],
    searchSignIn: ['Najprv sa prihláste.', 'Nejprve se přihlaste.', 'Sign in first.'],
    searching: ['Hľadám…', 'Hledám…', 'Searching…'],
    searchingProg: ['Hľadám… prehľadané {s}, nájdené {f}', 'Hledám… prohledáno {s}, nalezeno {f}', 'Searching… scanned {s}, found {f}'],
    sessionExpSearch: ['Relácia vypršala – prihláste sa znova.', 'Relace vypršela – přihlaste se znovu.', 'Session expired - sign in again.'],
    netErr: ['Chyba siete.', 'Chyba sítě.', 'Network error.'],
    searchFail: ['Vyhľadávanie zlyhalo: {m}', 'Vyhledávání selhalo: {m}', 'Search failed: {m}'],
    resultSummary: ['Súborov: {n} v skupinách servisných zákaziek: {g}', 'Souborů: {n} ve skupinách servisních zakázek: {g}', '{n} file(s) in {g} service order group(s)'],
    moreResults: [' – existujú ďalšie výsledky, upresnite vyhľadávanie', ' – existují další výsledky, upřesněte vyhledávání', ' - more results exist, refine the search'],
    noFiles: ['Nenašli sa žiadne súbory.', 'Nenalezeny žádné soubory.', 'No files found.'],
    online: ['online', 'online', 'online'],
    offline: ['offline', 'offline', 'offline'],
    confirmRemove: ['Odstrániť tento súbor z fronty nahrávania? NEBUDE nahraný.', 'Odstranit tento soubor z fronty nahrávání? NEBUDE nahrán.', 'Remove this file from the upload queue? It will NOT be uploaded.'],
    confirmDemo: ['Vymazať všetky súbory uložené v demo režime?', 'Smazat všechny soubory uložené v demo režimu?', 'Delete all files stored in demo mode?'],
    demoCleared: ['Demo úložisko vymazané', 'Demo úložiště vymazáno', 'Demo storage cleared'],
    cfgLoadErr: ['Nemožno načítať config.jsonc: {m}', 'Nelze načíst config.jsonc: {m}', 'Cannot load config.jsonc: {m}'],
    /* ---- static HTML ---- */
    scanTitle: ['Skenovať čiarový kód / QR / OCR', 'Skenovat čárový kód / QR / OCR', 'Scan barcode / QR / OCR'],
    scan: ['⌖ Skenovať', '⌖ Skenovat', '⌖ Scan'],
    storageDate: ['Dátum uloženia', 'Datum uložení', 'Storage date'],
    files: ['Súbory', 'Soubory', 'Files'],
    takePhoto: ['📷 Odfotiť', '📷 Vyfotit', '📷 Take photo'],
    gallery: ['🖼 Galéria', '🖼 Galerie', '🖼 Gallery'],
    filesBtn: ['📎 Súbory', '📎 Soubory', '📎 Files'],
    batchType: ['Typ pre všetky súbory nižšie', 'Typ pro všechny soubory níže', 'Type for all files below'],
    noFilesYet: ['Zatiaľ nie sú pridané žiadne súbory.', 'Zatím nejsou přidány žádné soubory.', 'No files added yet.'],
    save: ['Uložiť a nahrať', 'Uložit a nahrát', 'Save & upload'],
    clear: ['Vymazať', 'Vymazat', 'Clear'],
    uploadNow: ['Nahrať teraz', 'Nahrát nyní', 'Upload now'],
    queueEmpty: ['Nič nečaká na nahratie.', 'Nic nečeká na nahrání.', 'Nothing waiting for upload.'],
    demoClear: ['Vymazať demo úložisko', 'Smazat demo úložiště', 'Delete demo storage'],
    sTo: ['do (voliteľné, rozsah)', 'do (volitelné, rozsah)', 'to (optional, range)'],
    fileType: ['Typ súboru', 'Typ souboru', 'File type'],
    searchHint: ['VIN a ŠPZ sa hľadajú kdekoľvek v hodnote (napr. posledné číslice); číslo zákazky od začiatku. Vyplňte ľubovoľnú kombináciu.', 'VIN a SPZ se hledají kdekoli v hodnotě (např. poslední číslice); číslo zakázky od začátku. Vyplňte libovolnou kombinaci.', 'VIN and plate match anywhere in the value (e.g. last digits); order number matches the beginning. Fill any combination.'],
    search: ['Hľadať', 'Hledat', 'Search'],
    navUpload: ['Nahrať', 'Nahrát', 'Upload'],
    navQueue: ['Fronta', 'Fronta', 'Queue'],
    navSearch: ['Hľadať', 'Hledat', 'Search'],
    readNow: ['🔤 Prečítať teraz', '🔤 Přečíst nyní', '🔤 Read now'],
    photoOcr: ['📷 Foto → OCR', '📷 Foto → OCR', '📷 Photo → OCR'],
    picOcr: ['🖼 Obrázok → OCR', '🖼 Obrázek → OCR', '🖼 Picture → OCR'],
    cancel: ['✕ Zrušiť', '✕ Zrušit', '✕ Cancel'],
    cancelPlain: ['Zrušiť', 'Zrušit', 'Cancel'],
    chooseValue: ['Vyberte hodnotu', 'Vyberte hodnotu', 'Choose value'],
    zoom: ['Priblíženie', 'Přiblížení', 'Zoom'],
    language: ['Jazyk', 'Jazyk', 'Language']
  };
  const KEY = 'cf_lang';
  let cur = 'sk';
  const idx = () => LANGS.findIndex(l => l.code === cur);
  function t(key, vars) {
    const e = D[key]; let s = e ? (e[idx()] ?? e[2]) : key;
    if (vars) s = s.replace(/\{(\w+)\}/g, (m, k) => (k in vars ? vars[k] : m));
    return s;
  }
  function apply() {
    document.documentElement.lang = cur;
    document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.dataset.i18n); });
    document.querySelectorAll('[data-i18n-title]').forEach(el => { el.title = t(el.dataset.i18nTitle); });
    document.querySelectorAll('[data-i18n-aria]').forEach(el => { el.setAttribute('aria-label', t(el.dataset.i18nAria)); });
  }
  const I18N = {
    LANGS, t, apply,
    get lang() { return cur; },
    get locale() { return LANGS[idx()].locale; },
    init(def) {
      let l = null; try { l = localStorage.getItem(KEY); } catch { /* ignore */ }
      cur = LANGS.some(x => x.code === l) ? l : (LANGS.some(x => x.code === def) ? def : 'sk');
      apply();
    },
    set(code) {
      if (!LANGS.some(x => x.code === code)) return;
      cur = code; try { localStorage.setItem(KEY, code); } catch { /* ignore */ }
      apply();
    }
  };
  window.I18N = I18N; window.t = t;
})();
