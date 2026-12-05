# Koton Depo

Depo günlük istatistik uygulaması (Android APK + iPhone için web uygulaması).

- `src/` uygulama kodu, `src/firebase-config.js` Firebase ayarları
- `firestore.rules` Firebase güvenlik kuralları (Firestore > Kurallar sekmesine yapıştırılır)
- Her `main` güncellemesinde GitHub Actions APK'yı derler (Releases) ve web sürümünü GitHub Pages'e yayınlar.
