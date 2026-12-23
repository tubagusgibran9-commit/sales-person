# Report Sales Person & UPT 2026 — MDS 312

Dashboard laporan harian Sales Person, UPT, Divisi, dan Database Target dengan sinkronisasi real-time Firestore (`sales-person-c9aeb`) dan cache lokal.

## Deploy ke GitHub Pages
1. Upload `index.html` (dan folder `.github/workflows/deploy.yml`) ke repository GitHub (branch `main`).
2. Buka **Settings → Pages → Build and deployment → Source**, pilih **GitHub Actions**.
3. Setelah workflow selesai, buka URL GitHub Pages (lebih aman untuk Firebase Auth/Analytics/Firestore dibanding `file://`).
