// wasm_doc_helper.js
(function () {
  function isExecutableWriteSnippet(code) {
    if (!code) return false;
    if (!/\bXlsxrb\.write\s*\(\s*(?:["']|output_path\b)/.test(code)) return false;
    if (/\bXlsxrb\.write\s*\([^)]*\bpassword\s*:/.test(code)) return false;

    const readMatches = [...code.matchAll(/\bXlsxrb\.(?:read|load)\s*\(\s*["']([^"']+)["']/g)];
    for (const m of readMatches) {
      const target = m[1];
      const escaped = target.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const writeRe = new RegExp(`\\bXlsxrb\\.write\\s*\\(\\s*["']${escaped}["']`);
      if (!writeRe.test(code)) return false;
    }
    return true;
  }

  function encodeBytesBase64Url(bytes) {
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
  }

  function encodeCodeBase64Url(code) {
    return "b:" + encodeBytesBase64Url(new TextEncoder().encode(code));
  }

  async function encodeCodeForPlaygroundUrl(code) {
    const raw = new TextEncoder().encode(code);
    if (typeof CompressionStream === "function") {
      try {
        const cs = new CompressionStream("deflate-raw");
        const writer = cs.writable.getWriter();
        writer.write(raw);
        writer.close();
        const compressed = new Uint8Array(await new Response(cs.readable).arrayBuffer());
        return "z:" + encodeBytesBase64Url(compressed);
      } catch (_) {}
    }
    return "b:" + encodeBytesBase64Url(raw);
  }

  function setupOpenInPlaygroundLink(block) {
    const originalCode = block.textContent;
    if (!originalCode) return;

    const host = (block.parentElement && block.parentElement.classList.contains("code-block-wrapper"))
      ? block.parentElement
      : block;
    host.classList.add("wasm-code-host");

    const prefix = window.rdoc_rel_prefix || "./";
    const btnBar = document.createElement("div");
    btnBar.className = "wasm-quick-action-bar";

    const playLink = document.createElement("a");
    playLink.className = "wasm-quick-btn wasm-quick-playground-btn";
    playLink.href = `${prefix}preview.html#code=${encodeCodeBase64Url(originalCode)}`;
    playLink.innerHTML = `
      <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" style="margin-right: 6px;" aria-hidden="true">
        <polygon points="5 3 19 12 5 21 5 3"></polygon>
      </svg>Open in Playground
    `;

    btnBar.appendChild(playLink);
    host.parentNode.insertBefore(btnBar, host.nextSibling);

    encodeCodeForPlaygroundUrl(originalCode).then((encoded) => {
      playLink.href = `${prefix}preview.html#code=${encoded}`;
    }).catch(() => {});
  }

  document.addEventListener("DOMContentLoaded", () => {
    const isGalleryPage = Boolean(
      document.getElementById("galleryFilterBar") ||
      document.querySelector(".gallery-detail-actions")
    );
    if (!isGalleryPage) {
      document.querySelectorAll("pre.ruby").forEach((block) => {
        if (isExecutableWriteSnippet(block.textContent)) {
          setupOpenInPlaygroundLink(block);
        }
      });
    }
    setupGalleryFilter();
    setupGalleryLightbox();
    updateThemeToggleIcon();
  });

  // Ensure crisp SVG icons for theme toggle
  function updateThemeToggleIcon() {
    const toggleBtn = document.getElementById("theme-toggle") || document.getElementById("themeToggle");
    if (!toggleBtn) return;
    const theme = document.documentElement.getAttribute("data-theme") || "light";
    const sunSvg = `<svg class="theme-toggle-icon" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="5"></circle><line x1="12" y1="1" x2="12" y2="3"></line><line x1="12" y1="21" x2="12" y2="23"></line><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"></line><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"></line><line x1="1" y1="12" x2="3" y2="12"></line><line x1="21" y1="12" x2="23" y2="12"></line><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"></line><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"></line></svg>`;
    const moonSvg = `<svg class="theme-toggle-icon" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"></path></svg>`;
    toggleBtn.innerHTML = theme === "dark" ? sunSvg : moonSvg;
  }

  const docThemeObserver = new MutationObserver((mutations) => {
    for (const m of mutations) {
      if (m.type === "attributes" && m.attributeName === "data-theme") {
        updateThemeToggleIcon();
      }
    }
  });
  docThemeObserver.observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });

  // Category filter pills and keyword search for Visual Gallery Overview
  function setupGalleryFilter() {
    const filterBar = document.getElementById("galleryFilterBar");
    const grids = Array.from(document.querySelectorAll(".gallery-grid[data-category]"));
    if (!filterBar || !grids.length) return;

    const allCards = Array.from(document.querySelectorAll(".gallery-card"));
    let activeCategory = "ALL";
    let searchQuery = "";

    const gridSections = grids.map((grid) => {
      let heading = grid.previousElementSibling;
      while (heading && heading.tagName !== "H3") {
        heading = heading.previousElementSibling;
      }
      return {
        category: grid.dataset.category || "",
        grid: grid,
        heading: heading,
        cards: Array.from(grid.querySelectorAll(".gallery-card"))
      };
    });

    const controls = document.createElement("div");
    controls.className = "gallery-filter-controls";

    const searchWrap = document.createElement("div");
    searchWrap.className = "gallery-search-wrap";

    const searchInput = document.createElement("input");
    searchInput.type = "search";
    searchInput.className = "gallery-search-input";
    searchInput.placeholder = "Filter examples by feature, chart, format, or keyword...";
    searchInput.setAttribute("aria-label", "Filter visual examples");

    const countEl = document.createElement("span");
    countEl.className = "gallery-filter-count";

    searchWrap.appendChild(searchInput);
    searchWrap.appendChild(countEl);

    const pillsWrap = document.createElement("div");
    pillsWrap.className = "gallery-category-pills";

    function createPill(label, value, count) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = value === activeCategory ? "gallery-pill active" : "gallery-pill";
      btn.dataset.category = value;
      btn.textContent = `${label} (${count})`;
      btn.addEventListener("click", () => {
        activeCategory = value;
        pillsWrap.querySelectorAll(".gallery-pill").forEach((p) => {
          p.classList.toggle("active", p.dataset.category === activeCategory);
        });
        applyFilters();
      });
      return btn;
    }

    pillsWrap.appendChild(createPill("All", "ALL", allCards.length));
    gridSections.forEach((sec) => {
      pillsWrap.appendChild(createPill(sec.category, sec.category, sec.cards.length));
    });

    const emptyNotice = document.createElement("div");
    emptyNotice.className = "gallery-empty-notice";
    emptyNotice.textContent = "No matching examples found.";
    emptyNotice.style.display = "none";

    controls.appendChild(searchWrap);
    controls.appendChild(pillsWrap);
    filterBar.appendChild(controls);
    filterBar.appendChild(emptyNotice);

    function applyFilters() {
      const q = searchQuery.trim().toLowerCase();
      let visibleTotal = 0;

      gridSections.forEach((sec) => {
        const catMatches = activeCategory === "ALL" || sec.category === activeCategory;
        let visibleInCat = 0;

        sec.cards.forEach((card) => {
          const haystack = [
            card.dataset.title || "",
            card.dataset.name || "",
            card.dataset.category || "",
            card.dataset.desc || ""
          ].join(" ").toLowerCase();
          const show = catMatches && (!q || haystack.includes(q));
          card.style.display = show ? "" : "none";
          if (show) {
            visibleInCat++;
            visibleTotal++;
          }
        });

        sec.grid.style.display = visibleInCat > 0 ? "" : "none";
        if (sec.heading) {
          sec.heading.style.display = visibleInCat > 0 ? "" : "none";
        }
      });

      countEl.textContent = `Showing ${visibleTotal} of ${allCards.length}`;
      emptyNotice.style.display = visibleTotal === 0 ? "block" : "none";
    }

    searchInput.addEventListener("input", () => {
      searchQuery = searchInput.value;
      applyFilters();
    });

    applyFilters();
  }

  // Click-to-zoom lightbox for Visual Gallery preview images
  function setupGalleryLightbox() {
    const previewImages = document.querySelectorAll(".gallery-preview img");
    if (!previewImages.length) return;

    let lightbox = null;
    let lightboxImg = null;
    let lightboxCaption = null;

    function closeLightbox() {
      if (!lightbox) return;
      lightbox.classList.remove("open");
      lightbox.setAttribute("aria-hidden", "true");
    }

    function ensureLightbox() {
      if (lightbox) return lightbox;
      lightbox = document.createElement("div");
      lightbox.id = "galleryImageLightbox";
      lightbox.className = "gallery-lightbox";
      lightbox.setAttribute("role", "dialog");
      lightbox.setAttribute("aria-modal", "true");
      lightbox.setAttribute("aria-hidden", "true");
      lightbox.innerHTML = `
        <div class="gallery-lightbox-dialog">
          <div class="gallery-lightbox-header">
            <span class="gallery-lightbox-caption"></span>
            <button type="button" class="gallery-lightbox-close" aria-label="Close enlarged preview">&times;</button>
          </div>
          <div class="gallery-lightbox-body">
            <img class="gallery-lightbox-img" src="" alt="" />
          </div>
        </div>
      `;
      document.body.appendChild(lightbox);

      lightboxImg = lightbox.querySelector(".gallery-lightbox-img");
      lightboxCaption = lightbox.querySelector(".gallery-lightbox-caption");
      const closeBtn = lightbox.querySelector(".gallery-lightbox-close");

      closeBtn.addEventListener("click", closeLightbox);
      lightbox.addEventListener("click", (event) => {
        if (event.target === lightbox) {
          closeLightbox();
        }
      });
      document.addEventListener("keydown", (event) => {
        if (event.key === "Escape" && lightbox.classList.contains("open")) {
          closeLightbox();
        }
      });
      return lightbox;
    }

    previewImages.forEach((img) => {
      if (!img.title) {
        img.title = "Click to enlarge";
      }
      img.addEventListener("click", () => {
        ensureLightbox();
        lightboxImg.src = img.currentSrc || img.src;
        lightboxImg.alt = img.alt || "Enlarged preview";
        lightboxCaption.textContent = img.alt || "Preview";
        lightbox.classList.add("open");
        lightbox.setAttribute("aria-hidden", "false");
      });
    });
  }
})();
