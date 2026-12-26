# Portal AJK KePAK

Portal dalaman AJK Kelab Pensyarah dan AKP, Kolej Vokasional Alor Setar.

Paparan dihoskan di GitHub Pages. Semua data kekal dalam Google Sheet kelab dan dibaca melalui Google Apps Script.

## Susunan fail

| Fail | Kegunaan |
|---|---|
| `index.html` | Paparan laman |
| `config.js` | Alamat Apps Script |
| `api.js` | Penghubung kepada Apps Script |
| `img/` | Logo dan gambar |
| `apps-script/Kod.gs` | Salinan kod pelayan untuk rujukan |

## Pasang

1. Dalam Google Apps Script, tampal `Kod.gs` terkini dan simpan.
2. **Deploy > Manage deployments > ikon pensel > New version > Deploy**. Pastikan **Execute as: Me** dan **Who has access: Anyone**.
3. Salin alamat yang berakhir dengan `/exec` ke dalam `config.js`.
4. Di GitHub: **Settings > Pages > Deploy from a branch > main > / (root) > Save**.

## Keselamatan

Repo ini boleh dibaca oleh umum. Jangan muat naik fail Excel, no. kad pengenalan, kata laluan, resit atau ID Google Sheet. Kata laluan ditetapkan melalui menu KePAK dalam Google Sheet dan disemak di pelayan.
