(() => {
  "use strict";

  const catalog = JSON.parse(document.getElementById("catalog").textContent);
  const toolsById = new Map(catalog.tools.map((t) => [t.id, t]));
  const toolsBySlug = new Map(catalog.tools.map((t) => [t.slug, t]));
  const pathOf = (id) => `/${toolsById.get(id).slug}`;
  const $ = (id) => document.getElementById(id);

  const state = {
    tool: null,
    files: [],
    pages: [],      // [{p, r, src, selected}] untuk alat berpratinjau
    original: [],   // salinan urutan awal
    incoming: [],   // file dari beranda yang menunggu dipakai alat
    category: "all",
    busy: false,
    request: null,
    previewToken: 0,
    resultUrl: null,
    path: null,
    active: 0,      // baris terpilih di pencarian
  };
  const THUMB_LIMIT = 40 * 1048576;

  // ------------------------------------------------------------ bantu

  function el(tag, props = {}, ...children) {
    const node = document.createElement(tag);
    for (const [key, value] of Object.entries(props)) {
      if (value === undefined || value === null || value === false) continue;
      if (key === "class") node.className = value;
      else if (key === "html") node.innerHTML = value; // hanya untuk SVG ikon bawaan
      else if (key.startsWith("on")) node.addEventListener(key.slice(2), value);
      else if (key in node && typeof value !== "string") node[key] = value;
      else node.setAttribute(key, value === true ? "" : value);
    }
    node.append(...children.filter((c) => c !== null && c !== undefined && c !== false));
    return node;
  }

  const extension = (name) => (name.includes(".") ? name.slice(name.lastIndexOf(".")).toLowerCase() : "");

  function formatSize(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
    return `${(bytes / 1048576).toFixed(1).replace(".", ",")} MB`;
  }

  const fits = (tool, files) =>
    files.every((f) => tool.accept.includes(extension(f.name))) && (tool.multiple || files.length === 1);

  const MISSING = {
    office: "Server belum punya Microsoft Office atau LibreOffice.",
    ocr: "Data bahasa OCR belum terpasang di server.",
  };
  // Alasan alat belum bisa dipakai, atau string kosong bila siap.
  const blocked = (tool) => (tool.requires && !catalog.available[tool.requires] ? MISSING[tool.requires] : "");

  // Preferensi disimpan di browser; abaikan bila penyimpanan diblokir.
  const store = {
    get(key, fallback) {
      try { return JSON.parse(localStorage.getItem(key)) ?? fallback; } catch { return fallback; }
    },
    set(key, value) {
      try { localStorage.setItem(key, JSON.stringify(value)); } catch { /* tidak apa-apa */ }
    },
  };

  const tile = (tool) => el("span", { class: "tile", html: window.icon(tool.id) });
  // Cocok di awal kata, supaya "word" tidak ikut menemukan "password".
  const matches = (tool, query) => {
    const words = `${tool.name} ${tool.summary} ${tool.keywords}`.toLowerCase().split(/[^\p{L}\p{N}]+/u);
    return query.split(/\s+/).every((term) => !term || words.some((word) => word.startsWith(term)));
  };

  // ------------------------------------------------------------ menu dan tema

  function renderNav() {
    $("nav").replaceChildren(...catalog.categories.map((category) =>
      el("section", {},
        el("h2", {}, category.name),
        el("ul", {}, ...catalog.tools.filter((t) => t.category === category.id).map((t) =>
          el("li", {}, el("a", {
            href: pathOf(t.id), "data-tool": t.id, onclick: () => toggleMenu(false),
            html: window.icon(t.id),
          }, t.name)))))));
  }

  function markNav(id) {
    for (const link of document.querySelectorAll("#nav a, .quick a")) {
      if (link.getAttribute("href") === (id ? pathOf(id) : "")) link.setAttribute("aria-current", "page");
      else link.removeAttribute("aria-current");
    }
  }

  function toggleMenu(open) {
    $("menu").hidden = !open;
    $("scrim").hidden = !open;
    document.body.classList.toggle("menu-open", open);
    $("menuOpen").setAttribute("aria-expanded", String(open));
  }

  function labelTheme() {
    const label = document.documentElement.dataset.theme === "dark" ? "Pakai mode terang" : "Pakai mode gelap";
    $("theme").setAttribute("aria-label", label);
    $("theme").title = label;
  }

  function switchTheme() {
    const next = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
    document.documentElement.dataset.theme = next;
    try { localStorage.setItem("tema", next === "dark" ? "gelap" : "terang"); } catch { /* abaikan */ }
    labelTheme();
  }

  // ------------------------------------------------------------ pencarian

  function searchResults() {
    const query = $("search").value.trim().toLowerCase();
    const found = catalog.tools.filter((t) => matches(t, query));
    // Yang namanya cocok ditampilkan lebih dulu.
    return found.sort((a, b) => b.name.toLowerCase().includes(query) - a.name.toLowerCase().includes(query));
  }

  function renderSearch() {
    const found = searchResults();
    state.active = Math.min(state.active, Math.max(found.length - 1, 0));
    $("results").replaceChildren(...(found.length ? found.map((t, index) =>
      el("li", {
        id: `result-${t.id}`, role: "option", "data-cat": t.category, "aria-selected": String(index === state.active),
        onclick: () => choose(t),
        onmousemove: () => { if (state.active !== index) { state.active = index; renderSearch(); } },
      }, tile(t), el("span", {}, el("strong", {}, t.name), el("small", {}, blocked(t) || t.summary))))
      : [el("li", { class: "none" }, "Tidak ada alat dengan kata itu. Coba “gabung” atau “word”.")]));
    const selected = $("results").querySelector('[aria-selected="true"]');
    $("search").setAttribute("aria-activedescendant", selected ? selected.id : "");
    selected?.scrollIntoView({ block: "nearest" });
  }

  function openSearch() {
    toggleMenu(false);
    if ($("palette").open) return;
    $("search").value = "";
    state.active = 0;
    renderSearch();
    $("palette").showModal();
    $("search").focus();
  }

  function choose(tool) {
    $("palette").close();
    navigate(pathOf(tool.id));
  }

  // ------------------------------------------------------------ beranda

  function renderFilters() {
    const entries = [{ id: "all", name: "Semua" }, ...catalog.categories];
    $("filters").replaceChildren(...entries.map((c) =>
      el("button", {
        type: "button", class: "chip",
        "aria-pressed": String(state.category === c.id),
        onclick: () => { state.category = c.id; renderFilters(); renderTools(); },
      }, c.name)));
  }

  function renderRecent() {
    const recent = store.get("terakhir", []).filter((id) => toolsById.has(id));
    $("recent").hidden = !recent.length;
    $("recent").replaceChildren(...(recent.length ? [
      el("span", {}, "Terakhir dipakai"),
      ...recent.map((id) => el("a", { href: pathOf(id), html: window.icon(id) }, toolsById.get(id).name)),
    ] : []));
  }

  function renderTools() {
    const files = state.incoming;
    let shown = 0;
    const groups = [];

    for (const category of catalog.categories) {
      if (state.category !== "all" && state.category !== category.id) continue;
      const tools = catalog.tools.filter((t) =>
        t.category === category.id && (!files.length || fits(t, files)));
      if (!tools.length) continue;
      shown += tools.length;
      groups.push(el("section", { class: "group", "data-cat": category.id },
        el("h3", {}, category.name),
        el("ul", {}, ...tools.map((t) => el("li", {},
          el("a", { class: "tool", href: pathOf(t.id) },
            tile(t),
            el("span", { class: "tool-text" },
              el("strong", {}, t.name),
              el("span", {}, blocked(t) || t.summary))))))));
    }

    $("toolGroups").replaceChildren(...groups);
    $("noMatch").hidden = shown > 0;
    $("noMatch").textContent = files.length
      ? "Tidak ada alat yang cocok untuk gabungan file ini. Pilih file dengan jenis yang sama."
      : "Belum ada alat di kategori ini.";

    $("shortcuts").hidden = files.length > 0;
    $("picked").hidden = !files.length;
    if (files.length) {
      const label = files.length === 1 ? files[0].name : `${files.length} file`;
      $("pickedText").textContent = `${label} siap. Pilih alat di bawah.`;
    }
  }

  function takeHomeFiles(list) {
    if (!list.length) return;
    state.incoming = [...list];
    state.category = "all";
    renderFilters();
    renderTools();
    $("picked").scrollIntoView({ behavior: "smooth", block: "start" });
  }

  // ------------------------------------------------------------ ruang kerja

  function openTool(tool) {
    cancelRequest();
    state.tool = tool;
    state.files = [];
    resetPages();
    clearResult();
    showError("");

    $("workspace").dataset.cat = tool.category;
    $("toolIcon").innerHTML = window.icon(tool.id);
    $("toolName").textContent = tool.name;
    $("toolSummary").textContent = tool.summary;
    $("run").textContent = tool.action;
    store.set("terakhir", [tool.id, ...store.get("terakhir", []).filter((id) => id !== tool.id)].slice(0, 4));
    document.title = `${tool.name} | tools-pdf`;

    const input = $("fileInput");
    input.accept = tool.accept.join(",");
    input.multiple = tool.multiple;
    $("choose").textContent = tool.multiple ? "Pilih file" : "Pilih 1 file";
    const kinds = tool.accept.join(", ").replaceAll(".", "").toUpperCase();
    $("dropHint").textContent = blocked(tool)
      ? `Alat ini belum bisa dipakai. ${blocked(tool)}`
      : `atau tarik ke sini. Format ${kinds}, maksimal ${catalog.maxUploadMb} MB.`;

    renderOptions(tool);

    const carried = state.incoming.filter((f) => tool.accept.includes(extension(f.name)));
    state.incoming = [];
    if (carried.length) addFiles(carried);
    else renderFiles();
  }

  function addFiles(list) {
    const tool = state.tool;
    if (!tool || state.busy) return;
    clearResult();
    showError("");

    const incoming = [...list];
    const good = incoming.filter((f) => tool.accept.includes(extension(f.name)));
    if (good.length < incoming.length) {
      showError(`Sebagian file dilewati. ${tool.name} hanya menerima ${tool.accept.join(", ")}.`);
    }
    if (!good.length) return;

    let next = tool.multiple ? [...state.files, ...good] : [good[0]];
    if (next.length > catalog.maxFiles) {
      next = next.slice(0, catalog.maxFiles);
      showError(`Maksimal ${catalog.maxFiles} file sekali proses.`);
    }
    state.files = next;
    renderFiles();
    if (tool.pages) loadPreview();
  }

  function moveFile(from, to) {
    if (to < 0 || to >= state.files.length || from === to) return;
    state.files.splice(to, 0, ...state.files.splice(from, 1));
    renderFiles();
  }

  // Pratinjau halaman pertama, diminta satu per satu agar server tidak dibanjiri.
  const thumbs = new WeakMap();
  let thumbQueue = Promise.resolve();

  async function fetchFirstPage(blob, name) {
    const body = new FormData();
    body.append("files", blob, name);
    body.append("limit", "1");
    const response = await fetch("/api/preview", { method: "POST", body });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error);
    return data;
  }

  function firstPage(file) {
    if (!thumbs.has(file)) {
      const request = thumbQueue.then(() => fetchFirstPage(file, file.name));
      thumbQueue = request.catch(() => {});
      thumbs.set(file, request);
    }
    return thumbs.get(file);
  }

  function fileCard(file, index, sortable) {
    const kind = extension(file.name).slice(1);
    const thumb = el("span", { class: "thumb" }, el("span", { class: "ext" }, kind));
    const meta = el("span", {}, formatSize(file.size));

    if (file.type.startsWith("image/") && !/tiff?$/.test(file.type)) {
      const image = el("img", { alt: "", src: URL.createObjectURL(file), draggable: "false" });
      image.addEventListener("load", () => URL.revokeObjectURL(image.src));
      thumb.replaceChildren(image);
    } else if (kind === "pdf" && file.size <= THUMB_LIMIT) {
      thumb.classList.add("loading");
      firstPage(file).then((data) => {
        meta.textContent = `${data.total} halaman, ${formatSize(file.size)}`;
        if (data.pages[0]) thumb.replaceChildren(el("img", { alt: "", src: data.pages[0], draggable: "false" }));
      }).catch((error) => {
        if (/password/i.test(error.message)) meta.textContent = `Terkunci, ${formatSize(file.size)}`;
      }).finally(() => thumb.classList.remove("loading"));
    }

    const remove = iconButton(`Hapus ${file.name}`, "M6 6l12 12M18 6 6 18", () => {
      state.files.splice(index, 1);
      if (!state.files.length) {
        resetPages();
        renderOptions(state.tool);
      }
      showError("");
      renderFiles();
    });
    remove.classList.add("remove");

    return el("li", {
      class: "file", draggable: sortable ? "true" : false,
      ondragstart: (e) => { e.dataTransfer.setData("application/x-file", String(index)); },
      ondragover: (e) => { if (e.dataTransfer.types.includes("application/x-file")) e.preventDefault(); },
      ondrop: (e) => {
        const from = e.dataTransfer.getData("application/x-file");
        if (from === "") return;
        e.preventDefault(); e.stopPropagation();
        moveFile(Number(from), index);
      },
    },
      sortable && el("span", { class: "order" }, String(index + 1)),
      remove,
      thumb,
      el("span", { class: "file-text" }, el("strong", { title: file.name }, file.name), meta),
      sortable && el("span", { class: "file-move" },
        iconButton("Pindah ke depan", "M15 5l-7 7 7 7", () => moveFile(index, index - 1), index === 0),
        iconButton("Pindah ke belakang", "M9 5l7 7-7 7", () => moveFile(index, index + 1), index === state.files.length - 1)));
  }

  function renderFiles() {
    const { files, tool } = state;
    const total = files.reduce((sum, f) => sum + f.size, 0);
    const tooBig = total > catalog.maxUploadMb * 1048576;
    const finished = !$("done").hidden;

    $("drop").hidden = files.length > 0 || finished;
    $("fileArea").hidden = !files.length || finished;
    $("addMore").hidden = !tool.multiple;
    $("clearFiles").textContent = tool.multiple ? "Hapus semua" : "Ganti file";

    let summary = `${files.length} file, ${formatSize(total)}`;
    if (tooBig) summary += `. Melebihi batas ${catalog.maxUploadMb} MB.`;
    else if (tool.multiple && files.length > 1) summary += ". Geser kartu untuk mengubah urutan.";
    $("fileSummary").textContent = summary;

    const cards = files.map((file, index) => fileCard(file, index, tool.multiple && files.length > 1));
    if (tool.multiple && files.length) {
      cards.push(el("li", { class: "add-card" }, el("button", {
        type: "button", onclick: () => $("fileInput").click(),
        html: '<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12h14"/></svg>',
      }, "Tambah file")));
    }
    $("fileList").classList.toggle("single", !tool.multiple);
    $("fileList").replaceChildren(...cards);
    updateRun();
  }

  function iconButton(label, path, onclick, disabled = false) {
    return el("button", {
      type: "button", class: "icon-btn", "aria-label": label, title: label, disabled, onclick,
      html: `<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="${path}"/></svg>`,
    });
  }

  // ------------------------------------------------------------ pratinjau halaman

  function resetPages() {
    state.previewToken += 1;
    state.pages = [];
    state.original = [];
    $("pageGrid").replaceChildren();
    $("pagesStatus").hidden = true;
  }

  async function loadPreview() {
    resetPages();
    const token = state.previewToken;
    const status = $("pagesStatus");
    status.hidden = false;
    status.textContent = "Membuat pratinjau halaman…";
    updateRun();

    const body = new FormData();
    body.append("files", state.files[0]);
    try {
      const response = await fetch("/api/preview", { method: "POST", body });
      const data = await response.json();
      if (token !== state.previewToken) return;
      if (!response.ok) throw new Error(data.error);
      if (!data.pages.length) {
        status.textContent = state.tool.pages === "arrange"
          ? `Dokumen ${data.total} halaman terlalu panjang untuk disusun lewat pratinjau. Pisahkan dulu.`
          : `Dokumen ${data.total} halaman. Ketik nomor halamannya di panel samping.`;
        return;
      }
      state.pages = data.pages.map((src, p) => ({ p, r: 0, src, selected: false }));
      state.original = state.pages.map((page) => ({ ...page }));
      status.textContent = state.tool.pages === "arrange"
        ? "Geser untuk mengurutkan. Gunakan tombol di bawah halaman untuk memutar atau membuang."
        : "Klik halaman untuk memilih.";
      syncSelectionFromText();
      renderPages();
    } catch (error) {
      if (token !== state.previewToken) return;
      status.hidden = true;
      showError(error instanceof TypeError || error instanceof SyntaxError
        ? "Pratinjau gagal dimuat. Periksa koneksi ke server." : error.message);
    }
    updateRun();
  }

  function movePage(from, to) {
    if (to < 0 || to >= state.pages.length || from === to) return;
    state.pages.splice(to, 0, ...state.pages.splice(from, 1));
    renderPages();
  }

  function renderPages() {
    const arrange = state.tool.pages === "arrange";
    const grid = $("pageGrid");
    grid.dataset.mode = state.tool.id;

    grid.replaceChildren(...state.pages.map((page, index) => {
      const image = el("img", { src: page.src, alt: "", draggable: "false" });
      image.style.transform = `rotate(${page.r}deg)`;
      const label = `Halaman ${page.p + 1}`;

      if (!arrange) {
        return el("li", {}, el("button", {
          type: "button", class: "page pick", "aria-pressed": String(page.selected), "aria-label": label,
          onclick: (e) => {
            page.selected = !page.selected;
            e.currentTarget.setAttribute("aria-pressed", String(page.selected));
            writeSelectionToText();
          },
        }, el("span", { class: "paper" }, image), el("span", { class: "num" }, String(page.p + 1))));
      }

      return el("li", {
        class: "page", draggable: "true",
        ondragstart: (e) => { e.dataTransfer.setData("application/x-page", String(index)); },
        ondragover: (e) => { if (e.dataTransfer.types.includes("application/x-page")) e.preventDefault(); },
        ondrop: (e) => {
          const from = e.dataTransfer.getData("application/x-page");
          if (from === "") return;
          e.preventDefault(); e.stopPropagation();
          movePage(Number(from), index);
        },
      },
        el("span", { class: "paper" }, image),
        el("span", { class: "num" }, String(page.p + 1)),
        el("span", { class: "page-actions" },
          iconButton(`Geser ${label} ke kiri`, "M15 5l-7 7 7 7", () => movePage(index, index - 1), index === 0),
          iconButton(`Putar ${label}`, "M19 12a7 7 0 1 1-2.2-5.100M18 3v5h-5", () => {
            page.r = (page.r + 90) % 360; renderPages();
          }),
          iconButton(`Buang ${label}`, "M6 6l12 12M18 6 6 18", () => {
            state.pages.splice(index, 1); renderPages(); updateRun();
          }),
          iconButton(`Geser ${label} ke kanan`, "M9 5l7 7-7 7", () => movePage(index, index + 1), index === state.pages.length - 1)));
    }));
    if (arrange) renderArrangeOptions();
  }

  function toRanges(numbers) {
    const parts = [];
    for (let i = 0; i < numbers.length; i += 1) {
      let j = i;
      while (numbers[j + 1] === numbers[j] + 1) j += 1;
      parts.push(i === j ? `${numbers[i]}` : `${numbers[i]}-${numbers[j]}`);
      i = j;
    }
    return parts.join(", ");
  }

  function writeSelectionToText() {
    const input = $("options").elements.ranges;
    if (input) input.value = toRanges(state.pages.filter((p) => p.selected).map((p) => p.p + 1));
    updateRun();
  }

  function syncSelectionFromText() {
    const input = $("options").elements.ranges;
    if (!input || state.tool.pages !== "select") return;
    const chosen = new Set();
    for (const part of input.value.split(",")) {
      const match = part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
      if (!match) continue;
      const a = Number(match[1]);
      const b = Number(match[2] || match[1]);
      for (const page of state.pages) {
        if (page.p + 1 >= Math.min(a, b) && page.p + 1 <= Math.max(a, b)) chosen.add(page.p);
      }
    }
    state.pages.forEach((page) => { page.selected = chosen.has(page.p); });
  }

  // ------------------------------------------------------------ opsi

  function renderOptions(tool) {
    const form = $("options");
    form.replaceChildren();
    for (const field of tool.options) form.append(buildField(field));
    if (tool.pages === "arrange") renderArrangeOptions();
    applyVisibility();
  }

  function renderArrangeOptions() {
    const form = $("options");
    if (!state.pages.length) { form.replaceChildren(); return; }
    form.replaceChildren(
      el("p", { class: "help" }, `${state.pages.length} dari ${state.original.length} halaman akan disimpan.`),
      el("div", { class: "row" },
        el("button", {
          type: "button", class: "btn",
          onclick: () => { state.pages.forEach((p) => { p.r = (p.r + 90) % 360; }); renderPages(); },
        }, "Putar semua"),
        el("button", {
          type: "button", class: "btn",
          onclick: () => { state.pages = state.original.map((p) => ({ ...p })); renderPages(); updateRun(); },
        }, "Kembalikan")));
  }

  function buildField(field) {
    const id = `opt-${field.name}`;
    const wrap = el("div", { class: "field", "data-field": field.name });
    const help = field.help ? el("p", { class: "help", id: `${id}-help` }, field.help) : null;

    if (field.type === "choice") {
      wrap.append(el("fieldset", {},
        el("legend", {}, field.label),
        el("div", { class: "segments" }, ...field.choices.map((c) => el("label", {},
          el("input", { type: "radio", name: field.name, value: c.value, checked: c.value === String(field.default) }),
          el("span", {}, c.label))))), help || "");
      return wrap;
    }

    let control;
    if (field.type === "select") {
      control = el("select", { id, name: field.name },
        ...field.choices.map((c) => el("option", { value: c.value, selected: c.value === field.default }, c.label)));
    } else {
      control = el("input", {
        id, name: field.name, type: field.type,
        placeholder: field.placeholder, maxlength: field.maxlength && String(field.maxlength),
        min: field.min !== undefined && String(field.min), max: field.max !== undefined && String(field.max),
        autocomplete: field.type === "password" ? "new-password" : "off",
        "aria-describedby": help && `${id}-help`,
      });
      control.value = field.default;
    }

    const label = el("label", { for: id }, field.label);
    wrap.append(label);
    if (field.type === "range") {
      const output = el("output", { for: id }, `${field.default}${field.unit || ""}`);
      control.addEventListener("input", () => { output.textContent = `${control.value}${field.unit || ""}`; });
      label.append(output);
    }
    wrap.append(control, help || "");
    return wrap;
  }

  function applyVisibility() {
    const form = $("options");
    for (const field of state.tool.options) {
      if (!field.showIf) continue;
      const visible = Object.entries(field.showIf).every(([name, wanted]) =>
        [].concat(wanted).includes(form.elements[name]?.value));
      form.querySelector(`[data-field="${field.name}"]`).hidden = !visible;
    }
  }

  // ------------------------------------------------------------ proses

  function readyToRun() {
    const { tool, files, pages } = state;
    if (!tool || files.length < tool.minFiles || blocked(tool)) return false;
    if (files.reduce((s, f) => s + f.size, 0) > catalog.maxUploadMb * 1048576) return false;
    if (tool.pages === "arrange") return pages.length > 0;
    if (tool.pages === "select") return $("options").elements.ranges.value.trim() !== "";
    return true;
  }

  // Penjelasan mengapa tombol proses belum bisa ditekan.
  function waitingFor() {
    const { tool, files } = state;
    if (!tool || state.busy) return "";
    if (blocked(tool)) return blocked(tool);
    if (!files.length) return "Pilih file dulu.";
    if (files.length < tool.minFiles) return `Tambahkan minimal ${tool.minFiles} file.`;
    if (files.reduce((s, f) => s + f.size, 0) > catalog.maxUploadMb * 1048576) return "Ukuran file terlalu besar.";
    if (!readyToRun()) return tool.pages === "select" ? "Pilih halamannya dulu." : "Menunggu pratinjau halaman.";
    return "";
  }

  function updateRun() {
    const finished = !$("done").hidden;
    $("run").disabled = state.busy || !readyToRun();
    $("run").hidden = finished;
    $("runHint").textContent = finished ? "" : waitingFor();
    document.querySelector(".bench").classList.toggle("finished", finished);
    const current = finished ? 2 : state.files.length ? 1 : 0;
    [...$("steps").children].forEach((step, index) => {
      step.classList.toggle("passed", index < current);
      if (index === current) step.setAttribute("aria-current", "step");
      else step.removeAttribute("aria-current");
    });
  }

  function showError(message) {
    $("error").textContent = message;
    $("error").hidden = !message;
  }

  function setBusy(busy) {
    state.busy = busy;
    $("progress").hidden = !busy;
    $("workspace").classList.toggle("is-busy", busy);
    $("options").inert = busy;
    $("fileArea").inert = busy;
    updateRun();
  }

  function setProgress(fraction, text) {
    const fill = $("progressFill");
    fill.classList.toggle("indeterminate", fraction === null);
    fill.style.width = fraction === null ? "" : `${Math.round(fraction * 100)}%`;
    $("progressText").textContent = text;
  }

  function cancelRequest() {
    if (state.request) state.request.abort();
    state.request = null;
    if (state.busy) setBusy(false);
  }

  function run() {
    if (!readyToRun() || state.busy) return;
    showError("");
    const body = new FormData();
    state.files.forEach((file) => body.append("files", file));
    for (const [key, value] of new FormData($("options"))) body.append(key, value);
    if (state.tool.pages === "arrange") {
      body.append("pages", JSON.stringify(state.pages.map(({ p, r }) => ({ p, r }))));
    }

    const xhr = new XMLHttpRequest();
    state.request = xhr;
    xhr.open("POST", `/api/tools/${state.tool.id}`);
    xhr.responseType = "blob";
    xhr.upload.onprogress = (e) => {
      if (e.lengthComputable) setProgress(e.loaded / e.total, `Mengunggah ${Math.round((e.loaded / e.total) * 100)}%`);
    };
    const working = state.tool.id === "ocr" ? "Membaca teks, bisa beberapa menit…" : "Memproses file…";
    xhr.upload.onload = () => setProgress(null, working);
    xhr.onerror = () => {
      setBusy(false);
      showError("Tidak bisa menghubungi server. Pastikan aplikasinya masih berjalan.");
    };
    xhr.onload = async () => {
      state.request = null;
      setBusy(false);
      if (xhr.status !== 200) {
        let message = `Server menolak permintaan (kode ${xhr.status}).`;
        try { message = JSON.parse(await xhr.response.text()).error || message; } catch { /* bukan JSON */ }
        showError(message);
        return;
      }
      showResult(xhr.response, {
        name: decodeURIComponent(xhr.getResponseHeader("X-Filename") || "hasil"),
        original: Number(xhr.getResponseHeader("X-Original-Size")),
        notes: JSON.parse(decodeURIComponent(xhr.getResponseHeader("X-Notes") || "%5B%5D")),
      });
    };
    setBusy(true);
    setProgress(0, "Mengunggah…");
    xhr.send(body);
  }

  function clearResult() {
    if (state.resultUrl) URL.revokeObjectURL(state.resultUrl);
    state.resultUrl = null;
    $("done").hidden = true;
    $("done").replaceChildren();
  }

  function showResult(blob, info) {
    clearResult();
    state.resultUrl = URL.createObjectURL(blob);
    const download = el("a", { class: "btn btn-primary btn-big", href: state.resultUrl, download: info.name }, "Unduh hasil");
    const isPdf = info.name.toLowerCase().endsWith(".pdf");
    const art = el("div", { class: "result-art" },
      el("span", { class: "check", html: '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12.500 4.500 4.500L19 7.500"/></svg>' }));

    let saving = null;
    let sizes = formatSize(blob.size);
    if (state.tool.id === "compress" && blob.size < info.original) {
      const saved = Math.round((1 - blob.size / info.original) * 100);
      sizes = `${formatSize(info.original)} menjadi ${formatSize(blob.size)}`;
      saving = el("p", { class: "saving" }, `Hemat ${saved < 1 ? "kurang dari 1" : saved}%`);
    }

    // Hasil PDF bisa langsung diteruskan ke alat lain tanpa diunggah ulang secara manual.
    let next = null;
    if (isPdf && state.tool.id !== "protect") {
      const preferred = state.tool.id === "ocr" ? ["pdf-to-word", "pdf-to-excel"] : [];
      const ids = [...preferred, "compress", "merge", "organize", "watermark", "page-numbers", "protect"]
        .filter((id) => id !== state.tool.id).slice(0, 4);
      next = el("div", { class: "next" },
        el("p", {}, "Lanjutkan file ini dengan"),
        el("ul", {}, ...ids.map((id) => {
          const t = toolsById.get(id);
          return el("li", { "data-cat": t.category }, el("button", {
            type: "button",
            onclick: () => {
              state.incoming = [new File([blob], info.name, { type: "application/pdf" })];
              navigate(pathOf(id));
            },
          }, tile(t), t.name));
        })));
    }

    $("done").append(
      art,
      el("h3", {}, "File siap diunduh"),
      el("p", { class: "result-name" }, info.name),
      el("p", { class: "result-size" }, sizes),
      saving || "",
      ...info.notes.map((note) => el("p", { class: "note" }, note)),
      download,
      el("div", { class: "row" },
        el("button", { type: "button", class: "btn", onclick: () => { clearResult(); renderFiles(); } }, "Ubah pengaturan"),
        el("button", { type: "button", class: "btn", onclick: () => openTool(state.tool) }, "Mulai lagi")),
      next || "");
    $("done").hidden = false;
    renderFiles();
    $("done").focus({ preventScroll: true });
    window.scrollTo({ top: 0, behavior: "smooth" });
    download.click();

    if (isPdf && state.tool.id !== "protect" && blob.size <= THUMB_LIMIT) {
      fetchFirstPage(blob, info.name).then((data) => {
        if (data.pages[0] && art.isConnected) art.prepend(el("img", { alt: "Halaman pertama hasil", src: data.pages[0] }));
      }).catch(() => { /* pratinjau hanya pelengkap */ });
    }
  }

  // ------------------------------------------------------------ navigasi dan kejadian

  // Pindah halaman tanpa memuat ulang, dengan alamat yang bisa disalin dan ditandai.
  function navigate(path) {
    if (path === location.pathname) {
      toggleMenu(false);
      return;
    }
    history.pushState(null, "", path);
    route();
  }

  function route() {
    // Tautan "Langsung ke isi" hanya mengubah #; halamannya tetap sama.
    if (state.path === location.pathname) return;
    state.path = location.pathname;
    const tool = toolsBySlug.get(location.pathname.slice(1));
    const home = location.pathname === "/";
    toggleMenu(false);
    $("home").hidden = !home;
    $("workspace").hidden = !tool;
    $("missing").hidden = home || Boolean(tool);
    markNav(tool ? tool.id : "");
    if (tool) {
      openTool(tool);
    } else {
      cancelRequest();
      clearResult();
      state.tool = null;
      document.title = home ? "tools-pdf" : "Halaman tidak ditemukan | tools-pdf";
      renderRecent();
      renderFilters();
      renderTools();
    }
    window.scrollTo(0, 0);
  }

  for (const button of document.querySelectorAll("[data-search]")) button.addEventListener("click", openSearch);
  $("search").addEventListener("input", () => { state.active = 0; renderSearch(); });
  $("search").addEventListener("keydown", (e) => {
    const found = searchResults();
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      if (!found.length) return;
      state.active = (state.active + (e.key === "ArrowDown" ? 1 : -1) + found.length) % found.length;
      renderSearch();
    } else if (e.key === "Enter" && found[state.active]) {
      e.preventDefault();
      choose(found[state.active]);
    }
  });
  $("palette").addEventListener("click", (e) => { if (e.target === $("palette")) $("palette").close(); });
  window.addEventListener("keydown", (e) => {
    const typing = /^(INPUT|SELECT|TEXTAREA)$/.test(document.activeElement?.tagName);
    if (((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") || (e.key === "/" && !typing)) {
      e.preventDefault();
      openSearch();
    } else if (e.key === "Escape") toggleMenu(false);
  });

  $("menuOpen").addEventListener("click", () => toggleMenu($("menu").hidden));
  $("scrim").addEventListener("click", () => toggleMenu(false));
  $("theme").addEventListener("click", switchTheme);
  $("drop").addEventListener("click", (e) => { if (!e.target.closest("button")) $("fileInput").click(); });

  $("homeDrop").addEventListener("click", () => $("homeInput").click());
  $("homeInput").addEventListener("change", (e) => { takeHomeFiles(e.target.files); e.target.value = ""; });
  $("pickedClear").addEventListener("click", () => { state.incoming = []; renderTools(); });

  $("choose").addEventListener("click", () => $("fileInput").click());
  $("addMore").addEventListener("click", () => $("fileInput").click());
  $("fileInput").addEventListener("change", (e) => { addFiles(e.target.files); e.target.value = ""; });
  $("clearFiles").addEventListener("click", () => {
    state.files = [];
    resetPages();
    showError("");
    renderOptions(state.tool);
    renderFiles();
    if (!state.tool.multiple) $("fileInput").click();
  });

  $("options").addEventListener("input", (e) => {
    applyVisibility();
    if (e.target.name === "ranges" && state.tool.pages === "select") {
      syncSelectionFromText();
      renderPages();
    }
    updateRun();
  });
  $("options").addEventListener("submit", (e) => { e.preventDefault(); run(); });
  $("options").addEventListener("keydown", (e) => {
    if (e.key === "Enter" && e.target.tagName === "INPUT") { e.preventDefault(); run(); }
  });
  $("run").addEventListener("click", run);

  // Seret file dari komputer ke mana saja di halaman.
  const hasFiles = (e) => e.dataTransfer && [...e.dataTransfer.types].includes("Files");
  let depth = 0;
  window.addEventListener("dragenter", (e) => { if (hasFiles(e)) { depth += 1; document.body.classList.add("dragging"); } });
  window.addEventListener("dragleave", (e) => {
    if (!hasFiles(e)) return;
    depth = Math.max(depth - 1, 0);
    if (!depth) document.body.classList.remove("dragging");
  });
  window.addEventListener("dragover", (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener("drop", (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    depth = 0;
    document.body.classList.remove("dragging");
    if (state.tool) addFiles(e.dataTransfer.files);
    else takeHomeFiles(e.dataTransfer.files);
  });

  // Klik biasa pada tautan internal ditangani di sini; Ctrl+klik tetap membuka tab baru.
  document.addEventListener("click", (e) => {
    const link = e.target.closest("a[href]");
    if (!link || e.defaultPrevented || e.button !== 0 || e.ctrlKey || e.metaKey || e.shiftKey || e.altKey) return;
    const path = link.getAttribute("href");
    if (!path.startsWith("/") || link.hasAttribute("download")) return;
    e.preventDefault();
    navigate(path);
  });
  window.addEventListener("popstate", route);
  // Alamat lama (/#/tool/merge) tetap berfungsi.
  const legacy = location.hash.match(/^#\/(?:tool\/([\w-]+))?$/);
  if (legacy) history.replaceState(null, "", toolsById.has(legacy[1]) ? pathOf(legacy[1]) : "/");
  renderNav();
  labelTheme();
  route();
})();
