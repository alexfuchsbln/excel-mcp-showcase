// Shared by all pages in docs/: language switch DE/EN and jump to top.
// German is in the markup, English as a dictionary in <script type="application/json" id="i18n-en">.
// A video has its English recording in data-en-src and data-en-poster.
// Language: ?lang=en in the link, otherwise the last choice, otherwise the browser language.
(() => {
  const EN = JSON.parse(document.getElementById("i18n-en").textContent);
  // remember the German text per element; without English it stays German
  const texts = [...document.querySelectorAll("[data-i18n]")].map((el) => [el, el.dataset.i18n, el.innerHTML]);
  const arias = [...document.querySelectorAll("[data-i18n-aria]")].map((el) => [el, el.dataset.i18nAria, el.getAttribute("aria-label") ?? ""]);
  const videos = [...document.querySelectorAll("video[data-en-src]")].map((el) => [el, el.getAttribute("src"), el.getAttribute("poster")]);
  const buttons = document.querySelectorAll(".lang button");

  function setLang(lang) {
    const t = (key, de) => (lang === "en" ? EN[key] ?? de : de);
    for (const [el, key, de] of texts) el.innerHTML = t(key, de);
    for (const [el, key, de] of arias) el.setAttribute("aria-label", t(key, de));
    for (const [el, src, poster] of videos) {
      const wanted = lang === "en" ? el.dataset.enSrc : src;
      if (el.getAttribute("src") === wanted) continue;  // do not interrupt a running video
      el.poster = lang === "en" ? el.dataset.enPoster : poster;
      el.src = wanted;
    }
    document.documentElement.lang = lang;
    for (const b of buttons) b.setAttribute("aria-pressed", String(b.dataset.lang === lang));
    try { localStorage.setItem("lang", lang); } catch {}
  }
  for (const b of buttons) b.addEventListener("click", () => setLang(b.dataset.lang));
  let start = new URLSearchParams(location.search).get("lang");
  if (!start) try { start = localStorage.getItem("lang"); } catch {}
  if (!start) start = (navigator.language || "de").startsWith("de") ? "de" : "en";
  setLang(start === "en" ? "en" : "de");

  // Back to top: only visible after scrolling a little
  const top = document.querySelector(".to-top");
  if (!top) return;
  const show = () => top.classList.toggle("visible", scrollY > 600);
  addEventListener("scroll", show, { passive: true });
  show();
})();
