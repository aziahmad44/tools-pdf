// Ikon garis 24x24, satu per alat.
(() => {
  const page = '<path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/>';
  const out = (letter) =>
    `<path d="M4 9V3h8l3 3v3"/><path d="M12 21H4v-4"/><path d="M2 13h7m-3-3 3 3-3 3"/><text x="17.5" y="19">${letter}</text>`;
  const into = (letter) =>
    `<text x="6.5" y="16">${letter}</text><path d="M11 13h5m-2.500-2.500L16 13l-2.500 2.500"/><path d="M13 7V3h6l3 3v15h-9v-3"/>`;

  window.ICONS = {
    merge: '<path d="M4 3h7v7H4zM13 14h7v7h-7z"/><path d="M15 4v6h-3m0 0 2-2m-2 2 2 2M9 20v-6h3m0 0-2-2m2 2-2 2"/>',
    split: '<path d="M5 3h14v6H5zM5 15h14v6H5z"/><path d="M2 12h3m3 0h3m3 0h3m3 0h2"/>',
    organize: '<path d="M3 4h7v7H3zM14 4h7v7h-7zM3 15h7v6H3z"/><path d="M14 18h7m-3-3 3 3-3 3"/>',
    "extract-pages": `${page}<path d="M12 18v-7m-3 3 3-3 3 3"/>`,
    "remove-pages": `${page}<path d="m9 12 6 6m0-6-6 6"/>`,
    rotate: '<path d="M20 12a8 8 0 1 1-2.500-5.800"/><path d="M19 2v5h-5"/>',
    compress: '<path d="M4 4l5 5m0-4v4H5M20 4l-5 5m0-4v4h4M4 20l5-5m-4 0h4v4M20 20l-5-5m4 0h-4v4"/>',
    ocr: '<path d="M3 8V3h5M16 3h5v5M21 16v5h-5M8 21H3v-5M7 9h10M7 12h10M7 15h6"/>',
    repair: '<path d="M15 4a5 5 0 0 0-5 6.500L3 17.500 6.500 21l7-7A5 5 0 0 0 20 9l-3 3-4-1-1-4z"/>',
    "image-to-pdf": '<path d="M3 5h18v14H3z"/><circle cx="8.500" cy="10" r="1.500"/><path d="m3 17 6-5 4 3 3-3 5 5"/>',
    "word-to-pdf": into("W"),
    "excel-to-pdf": into("X"),
    "ppt-to-pdf": into("P"),
    "pdf-to-image": '<path d="M4 8V3h9l3 3v2"/><path d="M7 11h14v10H7z"/><path d="m7 19 4-4 3 3 2-2 5 4"/>',
    "pdf-to-word": out("W"),
    "pdf-to-excel": out("X"),
    "pdf-to-ppt": out("P"),
    "pdf-to-text": `${page}<path d="M9 12h6M9 15h6M9 18h4"/>`,
    watermark: '<path d="M12 3c3.500 4.500 6 7.500 6 11a6 6 0 0 1-12 0c0-3.500 2.500-6.500 6-11z"/><path d="M9 15a3 3 0 0 0 3 3"/>',
    "page-numbers": `${page}<text x="12" y="18">1</text>`,
    protect: '<path d="M5 11h14v10H5z"/><path d="M8 11V8a4 4 0 0 1 8 0v3M12 15v2"/>',
    unlock: '<path d="M5 11h14v10H5z"/><path d="M8 11V8a4 4 0 0 1 7.500-2M12 15v2"/>',
  };

  window.icon = (id) => `<svg class="icon" viewBox="0 0 24 24" aria-hidden="true">${window.ICONS[id] || page}</svg>`;
})();
