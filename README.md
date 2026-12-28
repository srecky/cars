# Evidencia km (Firebase + GitHub Pages)

## 1. Firebase (jednorazovo)
1. console.firebase.google.com → vytvoriť projekt.
2. Build → Authentication → Sign-in method → zapnúť **Email/Password**.
3. Build → Firestore Database → Create database (production mode).
4. Firestore → Rules → vložiť obsah `firestore.rules` → Publish.
5. Project settings → Your apps → Web (`</>`) → skopírovať `firebaseConfig` do `firebase-config.js`.
6. Authentication → Settings → Authorized domains → pridať `srecky.github.io`.

## 2. Prvý admin (ručne)
1. Authentication → Users → Add user (email + heslo). Skopírovať jeho **User UID**.
2. Firestore → Start collection `users` → Document ID = to UID, polia:
   `email` (string), `name` (string), `role` = `admin` (string), `active` = `true` (boolean).
3. Ďalších používateľov už pridáva admin v aplikácii (záložka Používatelia).

## 3. GitHub Pages
Settings → Pages → Deploy from branch → `main` / root. Adresa: https://srecky.github.io/cars/

## Poznámky
- Samoregistrácia nič nedá: bez profilu v `users` a `active=true` pravidlá zamietnu všetky dáta.
- Účty sa nemažú, len deaktivujú (zmazanie z Authentication je možné ručne v konzole).
- Vodič vidí len svoje jazdy (vynucujú pravidlá), admin všetky.

## Tankovanie
- Po zmene treba znova vložiť `firestore.rules` (pribudla kolekcia `fuel`) a dať Publish.
- QR z bloku: aplikácia z QR prečíta len identifikátor dokladu (`O-…`) a dátum/litre/cenu sa pokúsi dohľadať vo Finančnej správe (eKasa). Ak to prehliadač/sieť nedovolí, údaje sa vyplnia ručne.
