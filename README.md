
```html
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no">
    <title>Scanner QR Aset Kantor</title>

    <!-- Meta Tags PWA & Mobile Web App -->
    <meta name="theme-color" content="#1e40af">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
    <meta name="apple-mobile-web-app-title" content="AsetScan QR">
    <meta name="description" content="Aplikasi PWA Scanner QR Code Aset Kantor dengan penyimpanan lokal dan export Excel.">

    <!-- Tailwind CSS -->
    <script src="https://cdn.tailwindcss.com"></script>
    <!-- Font Inter -->
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
    <!-- Font Awesome Icons -->
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.1/css/all.min.css">
    <!-- Library html5-qrcode untuk scan QR via kamera & file gambar -->
    <script src="https://unpkg.com/html5-qrcode" type="text/javascript"></script>
    <!-- Library SheetJS (xlsx) untuk export Excel -->
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>

    <!-- Apple Touch Icon SVG Dinamis -->
    <link id="appleTouchIcon" rel="apple-touch-icon" href="">
    <link id="faviconIcon" rel="icon" type="image/svg+xml" href="">

    <script>
        tailwind.config = {
            theme: {
                extend: {
                    fontFamily: {
                        sans: ['Inter', 'sans-serif'],
                    }
                }
            }
        }
    </script>

    <style>
        body {
            font-family: 'Inter', sans-serif;
            -webkit-tap-highlight-color: transparent;
        }
        /* Kustomisasi tampilan kamera html5-qrcode */
        #reader {
            border: none !important;
            border-radius: 0.75rem;
            overflow: hidden;
            width: 100% !important;
        }
        #reader video {
            border-radius: 0.75rem;
            object-fit: cover;
            width: 100% !important;
        }
        #reader__dashboard_section_csr,
        #reader__dashboard_section_swaplink {
            display: none !important;
        }
        /* Animasi Toast */
        @keyframes toastSlideUp {
            from { transform: translateY(20px); opacity: 0; }
            to { transform: translateY(0); opacity: 1; }
        }
        .toast-enter {
            animation: toastSlideUp 0.25s ease-out forwards;
        }
    </style>
</head>
<body class="bg-slate-50 text-slate-800 antialiased min-h-screen pb-16">

    <!-- Header Sticky -->
    <header class="bg-blue-800 text-white sticky top-0 z-30 shadow-md">
        <div class="max-w-5xl mx-auto px-4 py-3 flex items-center justify-between gap-2">
            <div class="flex items-center gap-3 min-w-0">
                <div class="bg-white/15 p-2 rounded-xl shrink-0 border border-white/20">
                    <i class="fa-solid fa-qrcode text-xl"></i>
                </div>
                <div class="truncate">
                    <h1 class="font-bold text-base sm:text-lg leading-tight truncate">Scanner QR Aset</h1>
                    <p class="text-[11px] sm:text-xs text-blue-100 truncate">Inventaris Kantor • PWA Ready</p>
                </div>
            </div>

            <!-- Tombol Install di HP -->
            <button id="btnInstallApp" type="button"
                class="bg-amber-400 hover:bg-amber-300 active:scale-95 text-slate-900 font-bold text-xs sm:text-sm px-3 py-2 rounded-xl shadow-sm transition flex items-center gap-1.5 shrink-0">
                <i class="fa-solid fa-download"></i>
                <span>Install di HP</span>
            </button>
        </div>
    </header>

    <!-- Konten Utama -->
    <main class="max-w-5xl mx-auto px-4 pt-5 space-y-5">

        <!-- Grid Utama: Scanner & Form -->
        <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">

            <!-- Kolom Kiri: Pemindai QR Code -->
            <section class="lg:col-span-6 bg-white rounded-2xl shadow-sm border border-slate-200 p-4 sm:p-5 flex flex-col">
                <div class="flex items-center justify-between mb-3">
                    <h2 class="font-semibold text-slate-800 flex items-center gap-2 text-sm sm:text-base">
                        <span id="statusDot" class="w-2.5 h-2.5 rounded-full bg-slate-300"></span>
                        Pemindai QR Code
                    </h2>
                    <span class="text-xs font-medium bg-blue-50 text-blue-700 px-2.5 py-1 rounded-full">
                        <i class="fa-solid fa-boxes-stacked mr-1"></i>
                        <span id="badgeTotalTop">0</span> Data
                    </span>
                </div>

                <!-- Area Preview Kamera -->
                <div class="relative bg-slate-900 rounded-xl overflow-hidden min-h-[240px] flex items-center justify-center mb-4">
                    <div id="reader" class="w-full"></div>
                    <!-- Placeholder saat kamera belum aktif -->
                    <div id="cameraPlaceholder" class="text-center p-6 text-slate-400">
                        <i class="fa-solid fa-camera text-4xl mb-2.5 text-slate-600"></i>
                        <p class="text-sm font-medium text-slate-300">Kamera Belum Aktif</p>
                        <p class="text-xs mt-1 text-slate-400">Tekan <b>Mulai Scan Kamera</b> atau gunakan <b>Scan dari Foto / Galeri</b>.</p>
                    </div>
                </div>

                <!-- Tombol Kontrol Kamera -->
                <div class="grid grid-cols-2 gap-2.5 mb-3">
                    <button id="btnStartCamera" type="button"
                        class="w-full bg-blue-700 hover:bg-blue-800 active:scale-[0.98] text-white font-semibold py-2.5 px-3 rounded-xl shadow-sm transition flex items-center justify-center gap-2 text-sm">
                        <i class="fa-solid fa-video"></i>
                        <span>Mulai Scan Kamera</span>
                    </button>
                    <button id="btnStopCamera" type="button" disabled
                        class="w-full bg-slate-200 text-slate-400 font-semibold py-2.5 px-3 rounded-xl transition flex items-center justify-center gap-2 text-sm cursor-not-allowed">
                        <i class="fa-solid fa-stop"></i>
                        <span>Stop Kamera</span>
                    </button>
                </div>

                <!-- Tombol Scan dari Foto / Galeri -->
                <div class="mb-3">
                    <label for="qrFileInput"
                        class="w-full bg-emerald-50 hover:bg-emerald-100 active:scale-[0.98] text-emerald-800 border border-emerald-200 font-semibold py-2.5 px-4 rounded-xl transition flex items-center justify-center gap-2 text-sm cursor-pointer">
                        <i class="fa-solid fa-image text-emerald-600"></i>
                        <span>Scan dari Foto / Galeri</span>
                    </label>
                    <input type="file" id="qrFileInput" accept="image/*" capture="environment" class="hidden">
                </div>

                <!-- Pesan Status Scanner -->
                <div id="scannerStatus" class="hidden text-xs rounded-xl p-2.5 flex items-center gap-2 mt-auto"></div>
            </section>

            <!-- Kolom Kanan: Form Input Aset -->
            <section class="lg:col-span-6 bg-white rounded-2xl shadow-sm border border-slate-200 p-4 sm:p-5">
                <div class="flex items-center justify-between mb-4">
                    <h2 class="font-semibold text-slate-800 flex items-center gap-2 text-sm sm:text-base">
                        <i class="fa-solid fa-pen-to-square text-blue-700"></i>
                        Form Input Aset
                    </h2>
                    <button id="btnResetForm" type="button" class="text-xs font-medium text-slate-500 hover:text-slate-700 flex items-center gap-1">
                        <i class="fa-solid fa-rotate-left"></i> Kosongkan
                    </button>
                </div>

                <form id="assetForm" class="space-y-3.5">
                    <!-- Kode Asset (Wajib) -->
                    <div>
                        <label for="kodeAsset" class="block text-xs font-semibold text-slate-700 mb-1">
                            Kode Asset <span class="text-red-500">*</span>
                        </label>
                        <input type="text" id="kodeAsset" required placeholder="Hasil scan QR atau ketik manual"
                            class="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm font-mono bg-slate-50 focus:bg-white focus:border-blue-600 focus:ring-2 focus:ring-blue-200 outline-none transition">
                    </div>

                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                        <!-- Jenis Asset -->
                        <div>
                            <label for="jenisAsset" class="block text-xs font-semibold text-slate-700 mb-1">
                                Jenis Asset
                            </label>
                            <input type="text" id="jenisAsset" placeholder="Misal: Laptop, Printer"
                                class="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:border-blue-600 focus:ring-2 focus:ring-blue-200 outline-none transition">
                        </div>

                        <!-- Merk -->
                        <div>
                            <label for="merkAsset" class="block text-xs font-semibold text-slate-700 mb-1">
                                Merk
                            </label>
                            <input type="text" id="merkAsset" placeholder="Misal: Lenovo, Epson"
                                class="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:border-blue-600 focus:ring-2 focus:ring-blue-200 outline-none transition">
                        </div>
                    </div>

                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                        <!-- Kode Barang -->
                        <div>
                            <label for="kodeBarang" class="block text-xs font-semibold text-slate-700 mb-1">
                                Kode Barang
                            </label>
                            <input type="text" id="kodeBarang" placeholder="Misal: BRG-2026-001"
                                class="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm font-mono focus:border-blue-600 focus:ring-2 focus:ring-blue-200 outline-none transition">
                        </div>

                        <!-- Lokasi -->
                        <div>
                            <label for="lokasiAsset" class="block text-xs font-semibold text-slate-700 mb-1">
                                Lokasi
                            </label>
                            <input type="text" id="lokasiAsset" placeholder="Misal: Ruang Admin Lt. 2"
                                class="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:border-blue-600 focus:ring-2 focus:ring-blue-200 outline-none transition">
                        </div>
                    </div>

                    <!-- Waktu Scan (otomatis terisi saat scan/simpan) -->
                    <div>
                        <label for="waktuScan" class="block text-xs font-semibold text-slate-700 mb-1">
                            Waktu Scan <span class="text-slate-400 font-normal">(Otomatis)</span>
                        </label>
                        <input type="text" id="waktuScan" readonly placeholder="Terisi otomatis saat scan / simpan"
                            class="w-full rounded-xl border border-slate-200 bg-slate-100 px-3.5 py-2 text-xs font-mono text-slate-600 outline-none">
                    </div>

                    <button type="submit"
                        class="w-full bg-slate-900 hover:bg-slate-800 active:scale-[0.98] text-white font-semibold py-3 px-4 rounded-xl shadow-sm transition flex items-center justify-center gap-2 text-sm">
                        <i class="fa-solid fa-floppy-disk"></i>
                        <span>Simpan Data</span>
                    </button>
                </form>
            </section>
        </div>

        <!-- Ringkasan & Export Excel -->
        <section class="grid grid-cols-1 sm:grid-cols-3 gap-4">
            <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-4 flex items-center gap-3.5">
                <div class="bg-blue-50 text-blue-700 p-3 rounded-xl">
                    <i class="fa-solid fa-list-check text-xl"></i>
                </div>
                <div>
                    <p class="text-xs text-slate-500 font-medium">Total Aset Tersimpan</p>
                    <p id="statTotal" class="text-2xl font-bold text-slate-800">0</p>
                </div>
            </div>

            <div class="bg-white rounded-2xl shadow-sm border border-slate-200 p-4 flex items-center gap-3.5">
                <div class="bg-indigo-50 text-indigo-700 p-3 rounded-xl">
                    <i class="fa-solid fa-location-dot text-xl"></i>
                </div>
                <div>
                    <p class="text-xs text-slate-500 font-medium">Total Lokasi Terdata</p>
                    <p id="statLokasi" class="text-2xl font-bold text-slate-800">0</p>
                </div>
            </div>

            <button id="btnExportExcel" type="button"
                class="bg-emerald-600 hover:bg-emerald-700 active:scale-[0.98] text-white rounded-2xl shadow-sm p-4 transition flex items-center justify-center gap-3">
                <i class="fa-solid fa-file-excel text-2xl"></i>
                <div class="text-left">
                    <span class="block text-sm font-bold leading-tight">Export Excel (.xlsx)</span>
                    <span class="block text-[11px] text-emerald-100">Unduh semua data scan</span>
                </div>
            </button>
        </section>

        <!-- Tabel Riwayat Data Scan -->
        <section class="bg-white rounded-2xl shadow-sm border border-slate-200 overflow-hidden">
            <div class="p-4 sm:p-5 border-b border-slate-100 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
                <h2 class="font-semibold text-slate-800 flex items-center gap-2 text-sm sm:text-base">
                    <i class="fa-solid fa-clock-rotate-left text-blue-700"></i>
                    Riwayat Scan Aset
                </h2>
                <div class="flex flex-col sm:flex-row gap-2.5">
                    <div class="relative">
                        <i class="fa-solid fa-magnifying-glass text-slate-400 text-xs absolute left-3 top-1/2 -translate-y-1/2"></i>
                        <input type="text" id="searchInput" placeholder="Cari kode, jenis, merk, lokasi..."
                            class="w-full sm:w-64 pl-8 pr-3 py-2 text-xs rounded-xl border border-slate-300 focus:border-blue-600 focus:ring-2 focus:ring-blue-200 outline-none transition">
                    </div>
                    <button id="btnDeleteAll" type="button"
                        class="px-3.5 py-2 text-xs font-semibold text-red-600 bg-red-50 hover:bg-red-100 rounded-xl transition flex items-center justify-center gap-1.5">
                        <i class="fa-solid fa-trash-can"></i>
                        <span>Hapus Semua Data</span>
                    </button>
                </div>
            </div>

            <!-- Tabel Responsif -->
            <div class="overflow-x-auto">
                <table class="w-full text-left border-collapse">
                    <thead>
                        <tr class="bg-slate-50 text-slate-500 text-xs uppercase tracking-wider border-b border-slate-200">
                            <th class="px-4 py-3 font-semibold text-center w-12">No</th>
                            <th class="px-4 py-3 font-semibold whitespace-nowrap">Waktu Scan</th>
                            <th class="px-4 py-3 font-semibold whitespace-nowrap">Kode Asset</th>
                            <th class="px-4 py-3 font-semibold whitespace-nowrap">Jenis Asset</th>
                            <th class="px-4 py-3 font-semibold whitespace-nowrap">Merk</th>
                            <th class="px-4 py-3 font-semibold whitespace-nowrap">Kode Barang</th>
                            <th class="px-4 py-3 font-semibold whitespace-nowrap">Lokasi</th>
                            <th class="px-4 py-3 font-semibold text-center w-16">Hapus</th>
                        </tr>
                    </thead>
                    <tbody id="assetTableBody" class="divide-y divide-slate-100 text-sm text-slate-700"></tbody>
                </table>
            </div>

            <!-- Empty State -->
            <div id="emptyState" class="py-12 px-4 text-center">
                <div class="inline-flex items-center justify-center w-14 h-14 rounded-full bg-slate-100 text-slate-400 mb-3">
                    <i class="fa-solid fa-inbox text-2xl"></i>
                </div>
                <p class="text-sm font-medium text-slate-600">Belum ada data aset tersimpan</p>
                <p class="text-xs text-slate-400 mt-1">Pindai QR Code atau tambahkan data lewat form di atas.</p>
            </div>
        </section>

    </main>

    <!-- Modal Panduan Install (Fallback Android / iOS Safari) -->
    <div id="installGuideModal" class="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm hidden items-center justify-center p-4">
        <div class="bg-white rounded-2xl shadow-xl max-w-sm w-full p-5">
            <div class="flex items-center justify-between mb-3">
                <div class="flex items-center gap-2.5">
                    <div class="bg-blue-100 text-blue-700 p-2 rounded-xl">
                        <i class="fa-solid fa-mobile-screen-button text-lg"></i>
                    </div>
                    <h3 class="font-bold text-slate-800 text-base">Install di Layar Utama</h3>
                </div>
                <button id="btnCloseInstallModal" type="button" class="text-slate-400 hover:text-slate-600 p-1">
                    <i class="fa-solid fa-xmark text-lg"></i>
                </button>
            </div>

            <div class="space-y-3 text-sm text-slate-600 mb-5">
                <div class="bg-slate-50 rounded-xl p-3 border border-slate-200">
                    <p class="font-semibold text-slate-800 mb-1 flex items-center gap-1.5">
                        <i class="fa-brands fa-apple text-slate-700"></i> Pengguna iPhone (Safari):
                    </p>
                    <ol class="list-decimal list-inside text-xs space-y-1 text-slate-600">
                        <li>Ketuk ikon <b>Bagikan (Share)</b> di bagian bawah Safari.</li>
                        <li>Pilih <b>Tambahkan ke Layar Utama (Add to Home Screen)</b>.</li>
                        <li>Ketuk <b>Tambah (Add)</b> di pojok kanan atas.</li>
                    </ol>
                </div>
                <div class="bg-slate-50 rounded-xl p-3 border border-slate-200">
                    <p class="font-semibold text-slate-800 mb-1 flex items-center gap-1.5">
                        <i class="fa-brands fa-android text-emerald-600"></i> Pengguna Android (Chrome):
                    </p>
                    <ol class="list-decimal list-inside text-xs space-y-1 text-slate-600">
                        <li>Pastikan file dibuka melalui <b>HTTPS</b> (misal GitHub Pages / Netlify).</li>
                        <li>Ketuk ikon <b>titik tiga (⋮)</b> di kanan atas Chrome.</li>
                        <li>Pilih <b>Install aplikasi</b> atau <b>Tambahkan ke layar utama</b>.</li>
                    </ol>
                </div>
            </div>

            <button id="btnOkInstallModal" type="button"
                class="w-full bg-blue-700 hover:bg-blue-800 text-white font-semibold py-2.5 rounded-xl text-sm transition">
                Mengerti
            </button>
        </div>
    </div>

    <!-- Modal Konfirmasi Hapus -->
    <div id="confirmModal" class="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-sm hidden items-center justify-center p-4">
        <div class="bg-white rounded-2xl shadow-xl max-w-sm w-full p-5">
            <div class="flex items-center gap-3 mb-3">
                <div class="bg-red-100 text-red-600 p-2.5 rounded-full">
                    <i class="fa-solid fa-triangle-exclamation"></i>
                </div>
                <h3 id="confirmModalTitle" class="text-base font-bold text-slate-800">Konfirmasi Hapus</h3>
            </div>
            <p id="confirmModalMessage" class="text-sm text-slate-600 mb-5">Apakah Anda yakin ingin menghapus data ini?</p>
            <div class="flex justify-end gap-2.5">
                <button id="btnCancelModal" type="button" class="px-4 py-2 text-sm font-medium text-slate-600 bg-slate-100 hover:bg-slate-200 rounded-xl transition">Batal</button>
                <button id="btnConfirmModal" type="button" class="px-4 py-2 text-sm font-semibold text-white bg-red-600 hover:bg-red-700 rounded-xl transition">Ya, Hapus</button>
            </div>
        </div>
    </div>

    <!-- Toast Notification Container -->
    <div id="toastContainer" class="fixed bottom-4 left-4 right-4 sm:left-auto z-50 flex flex-col gap-2 pointer-events-none"></div>

    <script>
        /**
         * =====================================================
         * 1. GENERATE DINAMIS PWA MANIFEST & IKON SVG INLINE
         * =====================================================
         */
        function setupDynamicPWA() {
            // Ikon aplikasi SVG inline bertema Scanner QR biru
            const svgIcon = `
                <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 512 512">
                    <rect width="512" height="512" rx="112" fill="#1e40af"/>
                    <rect x="88" y="88" width="136" height="136" rx="24" fill="none" stroke="#ffffff" stroke-width="28"/>
                    <rect x="132" y="132" width="48" height="48" rx="8" fill="#ffffff"/>
                    <rect x="288" y="88" width="136" height="136" rx="24" fill="none" stroke="#ffffff" stroke-width="28"/>
                    <rect x="332" y="132" width="48" height="48" rx="8" fill="#ffffff"/>
                    <rect x="88" y="288" width="136" height="136" rx="24" fill="none" stroke="#ffffff" stroke-width="28"/>
                    <rect x="132" y="332" width="48" height="48" rx="8" fill="#ffffff"/>
                    <rect x="288" y="288" width="56" height="56" rx="10" fill="#fbbf24"/>
                    <rect x="368" y="368" width="56" height="56" rx="10" fill="#fbbf24"/>
                    <rect x="288" y="368" width="56" height="56" rx="10" fill="#ffffff"/>
                    <rect x="368" y="288" width="56" height="56" rx="10" fill="#ffffff"/>
                </svg>
            `.trim();

            const iconDataUrl = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svgIcon);
            document.getElementById('appleTouchIcon').href = iconDataUrl;
            document.getElementById('faviconIcon').href = iconDataUrl;

            // Buat Web App Manifest secara dinamis via Blob URL
            const manifest = {
                name: 'Scanner QR Aset Kantor',
                short_name: 'AsetScan QR',
                description: 'Scan QR Code Aset Kantor, simpan lokal, dan export ke Excel.',
                start_url: window.location.href,
                display: 'standalone',
                background_color: '#f8fafc',
                theme_color: '#1e40af',
                orientation: 'portrait',
                icons: [
                    { src: iconDataUrl, sizes: '192x192', type: 'image/svg+xml', purpose: 'any maskable' },
                    { src: iconDataUrl, sizes: '512x512', type: 'image/svg+xml', purpose: 'any maskable' }
                ]
            };

            try {
                const manifestBlob = new Blob([JSON.stringify(manifest)], { type: 'application/json' });
                const manifestUrl = URL.createObjectURL(manifestBlob);
                const link = document.createElement('link');
                link.rel = 'manifest';
                link.href = manifestUrl;
                document.head.appendChild(link);
            } catch (e) {
                console.warn('Manifest dinamis tidak dapat dibuat:', e);
            }
        }

        // Tangani event beforeinstallprompt untuk Android / Chrome
        let deferredInstallPrompt = null;
        window.addEventListener('beforeinstallprompt', (e) => {
            e.preventDefault();
            deferredInstallPrompt = e;
        });

        /**
         * =====================================================
         * 2. VARIABEL UTAMA & REFERENSI DOM
         * =====================================================
         */
        const STORAGE_KEY = 'scanner_qr_aset_kantor_pwa_v1';
        let assetsData = [];
        let html5QrCode = null;
        let isScanning = false;
        let lastScanCode = '';
        let lastScanTime = 0;
        let pendingDeleteAction = null;

        const btnInstallApp = document.getElementById('btnInstallApp');
        const installGuideModal = document.getElementById('installGuideModal');
        const btnCloseInstallModal = document.getElementById('btnCloseInstallModal');
        const btnOkInstallModal = document.getElementById('btnOkInstallModal');

        const btnStartCamera = document.getElementById('btnStartCamera');
        const btnStopCamera = document.getElementById('btnStopCamera');
        const qrFileInput = document.getElementById('qrFileInput');
        const cameraPlaceholder = document.getElementById('cameraPlaceholder');
        const statusDot = document.getElementById('statusDot');
        const scannerStatus = document.getElementById('scannerStatus');

        const assetForm = document.getElementById('assetForm');
        const kodeAssetInput = document.getElementById('kodeAsset');
        const jenisAssetInput = document.getElementById('jenisAsset');
        const merkAssetInput = document.getElementById('merkAsset');
        const kodeBarangInput = document.getElementById('kodeBarang');
        const lokasiAssetInput = document.getElementById('lokasiAsset');
        const waktuScanInput = document.getElementById('waktuScan');
        const btnResetForm = document.getElementById('btnResetForm');

        const assetTableBody = document.getElementById('assetTableBody');
        const emptyState = document.getElementById('emptyState');
        const searchInput = document.getElementById('searchInput');
        const btnDeleteAll = document.getElementById('btnDeleteAll');
        const btnExportExcel = document.getElementById('btnExportExcel');

        const statTotal = document.getElementById('statTotal');
        const statLokasi = document.getElementById('statLokasi');
        const badgeTotalTop = document.getElementById('badgeTotalTop');

        const confirmModal = document.getElementById('confirmModal');
        const confirmModalTitle = document.getElementById('confirmModalTitle');
        const confirmModalMessage = document.getElementById('confirmModalMessage');
        const btnCancelModal = document.getElementById('btnCancelModal');
        const btnConfirmModal = document.getElementById('btnConfirmModal');

        /**
         * =====================================================
         * 3. UTILITAS UMUM
         * =====================================================
         */
        function getFormattedNow() {
            const now = new Date();
            const pad = (n) => String(n).padStart(2, '0');
            return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`;
        }

        function escapeHtml(text) {
            if (!text) return '';
            const div = document.createElement('div');
            div.textContent = text;
            return div.innerHTML;
        }

        function playBeep() {
            try {
                const AudioCtx = window.AudioContext || window.webkitAudioContext;
                if (!AudioCtx) return;
                const ctx = new AudioCtx();
                const osc = ctx.createOscillator();
                const gain = ctx.createGain();
                osc.type = 'sine';
                osc.frequency.setValueAtTime(1000, ctx.currentTime);
                gain.gain.setValueAtTime(0.15, ctx.currentTime);
                gain.gain.exponentialRampToValueAtTime(0.01, ctx.currentTime + 0.12);
                osc.connect(gain);
                gain.connect(ctx.destination);
                osc.start();
                osc.stop(ctx.currentTime + 0.12);
            } catch (e) {}
        }

        function showToast(message, type = 'success') {
            const container = document.getElementById('toastContainer');
            const toast = document.createElement('div');
            const styles = {
                success: 'bg-slate-900 text-white border-l-4 border-emerald-400',
                error: 'bg-red-600 text-white border-l-4 border-red-200',
                info: 'bg-blue-700 text-white border-l-4 border-blue-200',
                warning: 'bg-amber-600 text-white border-l-4 border-amber-200'
            };
            const icons = {
                success: 'fa-circle-check text-emerald-400',
                error: 'fa-circle-exclamation text-white',
                info: 'fa-circle-info text-blue-200',
                warning: 'fa-triangle-exclamation text-amber-200'
            };
            toast.className = `toast-enter pointer-events-auto flex items-center gap-2.5 px-4 py-3 rounded-xl shadow-lg text-sm font-medium ${styles[type] || styles.info}`;
            toast.innerHTML = `<i class="fa-solid ${icons[type] || icons.info}"></i><span>${escapeHtml(message)}</span>`;
            container.appendChild(toast);
            setTimeout(() => {
                toast.style.opacity = '0';
                toast.style.transition = 'opacity 0.25s ease';
                setTimeout(() => toast.remove(), 250);
            }, 3000);
        }

        function setScannerStatus(msg, type = 'info') {
            scannerStatus.classList.remove('hidden', 'bg-blue-50', 'text-blue-700', 'bg-red-50', 'text-red-700', 'bg-emerald-50', 'text-emerald-700');
            if (type === 'error') {
                scannerStatus.classList.add('bg-red-50', 'text-red-700');
                scannerStatus.innerHTML = `<i class="fa-solid fa-triangle-exclamation"></i><span>${escapeHtml(msg)}</span>`;
            } else if (type === 'success') {
                scannerStatus.classList.add('bg-emerald-50', 'text-emerald-700');
                scannerStatus.innerHTML = `<i class="fa-solid fa-circle-check"></i><span>${escapeHtml(msg)}</span>`;
            } else {
                scannerStatus.classList.add('bg-blue-50', 'text-blue-700');
                scannerStatus.innerHTML = `<i class="fa-solid fa-video"></i><span>${escapeHtml(msg)}</span>`;
            }
        }

        /**
         * =====================================================
         * 4. PEMROSESAN HASIL SCAN QR (KAMERA & FOTO)
         * =====================================================
         */
        function handleQrResult(decodedText) {
            const raw = (decodedText || '').trim();
            if (!raw) return;

            playBeep();
            const waktuSekarang = getFormattedNow();
            waktuScanInput.value = waktuSekarang;

            // Cek jika hasil QR berformat JSON sesuai spesifikasi key
            if (raw.startsWith('{') && raw.endsWith('}')) {
                try {
                    const obj = JSON.parse(raw);
                    kodeAssetInput.value = obj.kode_asset || obj.kodeAsset || raw;
                    if (obj.jenis_asset || obj.jenisAsset) jenisAssetInput.value = obj.jenis_asset || obj.jenisAsset;
                    if (obj.merk) merkAssetInput.value = obj.merk;
                    if (obj.kode_barang || obj.kodeBarang) kodeBarangInput.value = obj.kode_barang || obj.kodeBarang;
                    if (obj.lokasi) lokasiAssetInput.value = obj.lokasi;
                    setScannerStatus(`QR JSON terbaca: ${kodeAssetInput.value}`, 'success');
                    showToast(`QR JSON berhasil diisi: ${kodeAssetInput.value}`, 'success');
                    return;
                } catch (e) {
                    // Lanjut sebagai teks biasa jika JSON tidak valid
                }
            }

            // Jika teks biasa, langsung masukkan ke field Kode Asset
            kodeAssetInput.value = raw;
            setScannerStatus(`QR terbaca: ${raw}`, 'success');
            showToast(`Kode Asset terisi: ${raw}`, 'info');
            jenisAssetInput.focus();
        }

        async function startCamera() {
            if (isScanning) return;
            try {
                cameraPlaceholder.classList.add('hidden');
                if (!html5QrCode) {
                    html5QrCode = new Html5Qrcode('reader');
                }
                await html5QrCode.start(
                    { facingMode: 'environment' },
                    { fps: 10, qrbox: { width: 220, height: 220 }, aspectRatio: 1.0 },
                    (decodedText) => {
                        const now = Date.now();
                        if (decodedText === lastScanCode && now - lastScanTime < 2000) return;
                        lastScanCode = decodedText;
                        lastScanTime = now;
                        handleQrResult(decodedText);
                    },
                    () => {}
                );
                isScanning = true;
                updateCameraUI(true);
                setScannerStatus('Kamera aktif. Arahkan ke QR Code aset.', 'info');
            } catch (err) {
                cameraPlaceholder.classList.remove('hidden');
                updateCameraUI(false);
                setScannerStatus('Izin kamera ditolak atau tidak tersedia. Gunakan tombol "Scan dari Foto / Galeri".', 'error');
                showToast('Gagal membuka kamera. Coba fitur Scan dari Foto.', 'error');
            }
        }

        async function stopCamera() {
            if (!html5QrCode || !isScanning) return;
            try {
                await html5QrCode.stop();
                isScanning = false;
                cameraPlaceholder.classList.remove('hidden');
                updateCameraUI(false);
                scannerStatus.classList.add('hidden');
            } catch (err) {
                console.error(err);
            }
        }

        function updateCameraUI(active) {
            if (active) {
                statusDot.className = 'w-2.5 h-2.5 rounded-full bg-emerald-500 animate-pulse';
                btnStartCamera.disabled = true;
                btnStartCamera.className = 'w-full bg-slate-200 text-slate-400 font-semibold py-2.5 px-3 rounded-xl transition flex items-center justify-center gap-2 text-sm cursor-not-allowed';
                btnStopCamera.disabled = false;
                btnStopCamera.className = 'w-full bg-red-600 hover:bg-red-700 active:scale-[0.98] text-white font-semibold py-2.5 px-3 rounded-xl shadow-sm transition flex items-center justify-center gap-2 text-sm';
            } else {
                statusDot.className = 'w-2.5 h-2.5 rounded-full bg-slate-300';
                btnStartCamera.disabled = false;
                btnStartCamera.className = 'w-full bg-blue-700 hover:bg-blue-800 active:scale-[0.98] text-white font-semibold py-2.5 px-3 rounded-xl shadow-sm transition flex items-center justify-center gap-2 text-sm';
                btnStopCamera.disabled = true;
                btnStopCamera.className = 'w-full bg-slate-200 text-slate-400 font-semibold py-2.5 px-3 rounded-xl transition flex items-center justify-center gap-2 text-sm cursor-not-allowed';
            }
        }

        // Scan dari Foto / Galeri
        qrFileInput.addEventListener('change', async (e) => {
            const file = e.target.files[0];
            if (!file) return;

            try {
                if (isScanning) await stopCamera();
                if (!html5QrCode) html5QrCode = new Html5Qrcode('reader');
                setScannerStatus('Membaca QR Code dari foto...', 'info');
                const decodedText = await html5QrCode.scanFile(file, true);
                handleQrResult(decodedText);
            } catch (err) {
                setScannerStatus('QR Code tidak ditemukan pada foto. Pastikan foto jelas & tidak buram.', 'error');
                showToast('Gagal membaca QR dari foto.', 'warning');
            } finally {
                qrFileInput.value = '';
            }
        });

        /**
         * =====================================================
         * 5. PENYIMPANAN LOCALSTORAGE, TABEL & EXPORT EXCEL
         * =====================================================
         */
        function loadData() {
            try {
                const raw = localStorage.getItem(STORAGE_KEY);
                assetsData = raw ? JSON.parse(raw) : [];
            } catch (e) {
                assetsData = [];
            }
        }

        function saveData() {
            localStorage.setItem(STORAGE_KEY, JSON.stringify(assetsData));
        }

        function renderTable() {
            const keyword = searchInput.value.trim().toLowerCase();
            const filtered = assetsData.filter(item =>
                (item.kodeAsset || '').toLowerCase().includes(keyword) ||
                (item.jenisAsset || '').toLowerCase().includes(keyword) ||
                (item.merk || '').toLowerCase().includes(keyword) ||
                (item.kodeBarang || '').toLowerCase().includes(keyword) ||
                (item.lokasi || '').toLowerCase().includes(keyword)
            );

            assetTableBody.innerHTML = '';
            if (filtered.length === 0) {
                emptyState.classList.remove('hidden');
                return;
            }
            emptyState.classList.add('hidden');

            filtered.forEach((item, idx) => {
                const tr = document.createElement('tr');
                tr.className = 'hover:bg-slate-50 transition';
                tr.innerHTML = `
                    <td class="px-4 py-3 text-center text-xs font-medium text-slate-500">${idx + 1}</td>
                    <td class="px-4 py-3 text-xs font-mono text-slate-500 whitespace-nowrap">${escapeHtml(item.waktuScan)}</td>
                    <td class="px-4 py-3 text-sm font-semibold font-mono text-blue-700 whitespace-nowrap">${escapeHtml(item.kodeAsset)}</td>
                    <td class="px-4 py-3 text-sm text-slate-700 whitespace-nowrap">${escapeHtml(item.jenisAsset)}</td>
                    <td class="px-4 py-3 text-sm text-slate-600 whitespace-nowrap">${escapeHtml(item.merk)}</td>
                    <td class="px-4 py-3 text-xs font-mono text-slate-700 whitespace-nowrap">${escapeHtml(item.kodeBarang)}</td>
                    <td class="px-4 py-3 text-sm text-slate-600 whitespace-nowrap">${escapeHtml(item.lokasi)}</td>
                    <td class="px-4 py-3 text-center">
                        <button type="button" onclick="confirmDeleteRow(${item.id})"
                            class="text-slate-400 hover:text-red-600 hover:bg-red-50 p-1.5 rounded-lg transition" title="Hapus baris">
                            <i class="fa-solid fa-trash-can"></i>
                        </button>
                    </td>
                `;
                assetTableBody.appendChild(tr);
            });
        }

        function updateStats() {
            const total = assetsData.length;
            const uniqueLokasi = new Set(
                assetsData.map(i => (i.lokasi || '').trim().toLowerCase()).filter(v => v && v !== '-')
            ).size;
            statTotal.textContent = total;
            badgeTotalTop.textContent = total;
            statLokasi.textContent = uniqueLokasi;
        }

        function exportToExcel() {
            if (assetsData.length === 0) {
                showToast('Belum ada data untuk diekspor.', 'warning');
                return;
            }
            try {
                const rows = assetsData.map((item, idx) => ({
                    'No': idx + 1,
                    'Waktu Scan': item.waktuScan,
                    'Kode Asset': item.kodeAsset,
                    'Jenis Asset': item.jenisAsset,
                    'Merk': item.merk,
                    'Kode Barang': item.kodeBarang,
                    'Lokasi': item.lokasi
                }));

                const ws = XLSX.utils.json_to_sheet(rows);
                ws['!cols'] = [
                    { wch: 5 },  // No
                    { wch: 20 }, // Waktu Scan
                    { wch: 22 }, // Kode Asset
                    { wch: 20 }, // Jenis Asset
                    { wch: 18 }, // Merk
                    { wch: 20 }, // Kode Barang
                    { wch: 22 }  // Lokasi
                ];

                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, 'Data Aset');

                const today = new Date().toISOString().split('T')[0];
                const fileName = `Data_Aset_Kantor_${today}.xlsx`;
                XLSX.writeFile(wb, fileName);
                showToast(`Berhasil mengunduh ${fileName}`, 'success');
            } catch (err) {
                console.error(err);
                showToast('Gagal mengekspor Excel.', 'error');
            }
        }

        /**
         * =====================================================
         * 6. MODAL KONFIRMASI & EVENT LISTENERS
         * =====================================================
         */
        function openConfirmModal(title, message, onConfirm) {
            confirmModalTitle.textContent = title;
            confirmModalMessage.textContent = message;
            pendingDeleteAction = onConfirm;
            confirmModal.classList.remove('hidden');
            confirmModal.classList.add('flex');
        }

        function closeConfirmModal() {
            confirmModal.classList.add('hidden');
            confirmModal.classList.remove('flex');
            pendingDeleteAction = null;
        }

        window.confirmDeleteRow = function(id) {
            openConfirmModal(
                'Hapus Data Aset?',
                'Baris data ini akan dihapus permanen dari daftar.',
                () => {
                    assetsData = assetsData.filter(item => item.id !== id);
                    saveData();
                    renderTable();
                    updateStats();
                    showToast('Data berhasil dihapus.', 'info');
                }
            );
        };

        // Tombol Install di HP
        btnInstallApp.addEventListener('click', async () => {
            if (deferredInstallPrompt) {
                deferredInstallPrompt.prompt();
                const { outcome } = await deferredInstallPrompt.userChoice;
                if (outcome === 'accepted') {
                    showToast('Aplikasi sedang di-install di HP Anda!', 'success');
                }
                deferredInstallPrompt = null;
            } else {
                installGuideModal.classList.remove('hidden');
                installGuideModal.classList.add('flex');
            }
        });

        btnCloseInstallModal.addEventListener('click', () => {
            installGuideModal.classList.add('hidden');
            installGuideModal.classList.remove('flex');
        });
        btnOkInstallModal.addEventListener('click', () => {
            installGuideModal.classList.add('hidden');
            installGuideModal.classList.remove('flex');
        });

        btnStartCamera.addEventListener('click', startCamera);
        btnStopCamera.addEventListener('click', stopCamera);

        btnResetForm.addEventListener('click', () => {
            assetForm.reset();
            waktuScanInput.value = '';
        });

        assetForm.addEventListener('submit', (e) => {
            e.preventDefault();
            const kodeAsset = kodeAssetInput.value.trim();
            if (!kodeAsset) {
                showToast('Kode Asset wajib diisi!', 'warning');
                kodeAssetInput.focus();
                return;
            }

            const newItem = {
                id: Date.now() + Math.floor(Math.random() * 1000),
                waktuScan: waktuScanInput.value.trim() || getFormattedNow(),
                kodeAsset: kodeAsset,
                jenisAsset: jenisAssetInput.value.trim() || '-',
                merk: merkAssetInput.value.trim() || '-',
                kodeBarang: kodeBarangInput.value.trim() || '-',
                lokasi: lokasiAssetInput.value.trim() || '-'
            };

            assetsData.unshift(newItem);
            saveData();
            renderTable();
            updateStats();
            showToast(`Data ${kodeAsset} berhasil disimpan.`, 'success');

            assetForm.reset();
            waktuScanInput.value = '';
        });

        searchInput.addEventListener('input', renderTable);

        btnDeleteAll.addEventListener('click', () => {
            if (assetsData.length === 0) {
                showToast('Tidak ada data untuk dihapus.', 'info');
                return;
            }
            openConfirmModal(
                'Hapus Semua Data?',
                `Seluruh (${assetsData.length}) data scan akan dihapus permanen. Lanjutkan?`,
                () => {
                    assetsData = [];
                    saveData();
                    renderTable();
                    updateStats();
                    showToast('Seluruh data telah dihapus.', 'info');
                }
            );
        });

        btnCancelModal.addEventListener('click', closeConfirmModal);
        btnConfirmModal.addEventListener('click', () => {
            if (typeof pendingDeleteAction === 'function') pendingDeleteAction();
            closeConfirmModal();
        });

        btnExportExcel.addEventListener('click', exportToExcel);

        // Inisialisasi saat halaman dimuat
        window.addEventListener('DOMContentLoaded', () => {
            setupDynamicPWA();
            loadData();
            renderTable();
            updateStats();
        });
    </script>
</body>
</html>
```
