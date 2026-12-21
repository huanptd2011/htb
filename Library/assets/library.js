"use strict";

const byId = (id) => document.getElementById(id);
const content = byId("content");
const search = byId("query");
const sidebar = byId("sidebar");
const menu = document.querySelector(".mobile-menu");
const viewer = byId("image-viewer");
const storageKey = "htb-study-library-portable-v1";
const int = new Intl.NumberFormat("en");
const filters = [["all", "All paths"], ["Job role", "Job roles"], ["Skill", "Skills"], ["LetsDefend", "LetsDefend"]];
let library = [];
let pathsById = new Map();
let modulesById = new Map();
let activeFilter = "all";
let renderVersion = 0;
const progress = readProgress();
const expandedPaths = new Set(progress.expandedPaths);
const collapsedGroups = new Set(progress.collapsedGroups);
const chunks = new Map();
const pendingChunks = new Map();
const parser = window.markdownit({ html: true, linkify: false });

window.studyMarkdownChunk = (key, markdown) => {
  if (/^[\da-f]{32}$/.test(key) && typeof markdown === "string") chunks.set(key, markdown);
};

function readProgress() {
  try {
    const saved = JSON.parse(localStorage.getItem(storageKey));
    if (saved && Array.isArray(saved.completed)) {
      return {
        completed: new Set(saved.completed.filter((id) => typeof id === "string")),
        recent: saved.recent,
        expandedPaths: Array.isArray(saved.expandedPaths) ? saved.expandedPaths : [],
        collapsedGroups: Array.isArray(saved.collapsedGroups) ? saved.collapsedGroups : [],
      };
    }
  } catch {
    // The reader works even when browser storage is unavailable.
  }
  return { completed: new Set(), recent: null, expandedPaths: [], collapsedGroups: [] };
}

function saveProgress() {
  try {
    localStorage.setItem(storageKey, JSON.stringify({
      completed: [...progress.completed],
      recent: progress.recent,
      expandedPaths: [...expandedPaths],
      collapsedGroups: [...collapsedGroups],
    }));
  } catch {
    // Keep progress usable for this visit.
  }
}

function element(tag, attributes = {}, ...items) {
  const node = document.createElement(tag);
  for (const [name, value] of Object.entries(attributes)) {
    node.setAttribute(name, value);
  }
  node.append(...items.flat().filter((item) => item !== null && item !== undefined));
  return node;
}

function chooseLabel(count, singular, plural) {
  return int.format(count) + " " + (count === 1 ? singular : plural);
}

function currentRoute() {
  const [, view, key] = location.hash.split("/");
  if (view === "path" && pathsById.has(key)) return { view, path: pathsById.get(key) };
  if (view === "read" && modulesById.has(key)) return { view, ...modulesById.get(key) };
  return { view: "home" };
}

function pathUrl(path) {
  return "#/path/" + path.id;
}

function moduleUrl(module) {
  return "#/read/" + module.id;
}

function paintSidebar(route, query) {
  const home = document.querySelector(".sidebar-home");
  if (route.view === "home" && !query) home.setAttribute("aria-current", "page");
  else home.removeAttribute("aria-current");
  const nav = byId("path-nav");
  nav.replaceChildren();
  for (const [kind, label] of [["Category", "Module categories"], ["LetsDefend", "LetsDefend"], ["Job role", "Job role paths"], ["Skill", "Skill paths"]]) {
    const groups = library.filter((path) => path.kind === kind);
    if (!groups.length) continue;
    const disclosure = element("details", { class: "nav-group" },
      element("summary", { class: "nav-heading" }, label));
    disclosure.open = !collapsedGroups.has(kind);
    disclosure.addEventListener("toggle", () => {
      if (!disclosure.isConnected) return;
      if (disclosure.open) collapsedGroups.delete(kind);
      else collapsedGroups.add(kind);
      saveProgress();
    });
    for (const path of groups) {
      const current = !query && route.path?.id === path.id;
      const titleLink = element("a", { class: "nav-link", href: pathUrl(path) },
        pathImage(path, "nav-path-logo"), path.title);
      if (current) titleLink.setAttribute("aria-current", "location");
      if (kind === "Category") {
        titleLink.prepend(element("span", { class: "category-dot " + path.title.toLowerCase(), "aria-hidden": "true" }));
        disclosure.append(titleLink);
        continue;
      }
      const pathRow = element("div", { class: "nav-path-row" }, titleLink);
      const list = element("ul", { id: "nav-" + path.id, class: "nav-modules" }, path.modules.map((module) => {
        const link = element("a", { href: moduleUrl(module) },
          element("span", { class: "nav-module-number", "aria-hidden": "true" }, moduleNumber(module)), module.title);
        if (current && route.module?.id === module.id) link.setAttribute("aria-current", "page");
        return element("li", {}, link);
      }));
      const toggle = element("button", {
        class: "nav-toggle", type: "button", "aria-controls": list.id,
        title: chooseLabel(path.modules.length, "module", "modules"),
      });
      function syncToggle() {
        const open = expandedPaths.has(path.id);
        list.hidden = !open;
        toggle.setAttribute("aria-expanded", String(open));
        toggle.setAttribute("aria-label", (open ? "Hide modules in " : "Show modules in ") + path.title);
      }
      syncToggle();
      toggle.addEventListener("click", () => {
        if (expandedPaths.has(path.id)) expandedPaths.delete(path.id);
        else expandedPaths.add(path.id);
        syncToggle();
        saveProgress();
      });
      titleLink.addEventListener("click", () => {
        expandedPaths.add(path.id);
        syncToggle();
        saveProgress();
      });
      pathRow.append(toggle);
      disclosure.append(pathRow, list);
    }
    nav.append(disclosure);
  }
}

function category(path) {
  if (path.kind === "Category") {
    return element("span", { class: "category category-label " + path.title.toLowerCase() }, "Module category");
  }
  const classes = ["category"];
  if (path.kind === "Skill") classes.push("skill");
  else if (path.kind === "LetsDefend") classes.push("letsdefend");
  return element("span", { class: classes.join(" ") }, path.kind + " path");
}

function pathImage(path, className) {
  if (!path.logo) return null;
  const logo = path.kind === "LetsDefend" && className !== "path-head-logo" ? "letsdefend-mark.svg" : path.logo;
  const classes = className + (path.kind === "LetsDefend" ? " letsdefend-logo" : "");
  return element("img", { class: classes, src: "Library/assets/path-logos/" + encodeURIComponent(logo),
    alt: "", loading: "lazy", decoding: "async" });
}

function countCompleted(path) {
  return path.modules.filter((module) => progress.completed.has(module.course)).length;
}

function progressBar(current, total) {
  return element("progress", { class: "progress", value: current, max: total, "aria-label": "Modules marked read" });
}

function pathCard(path) {
  const done = countCompleted(path);
  const total = path.modules.length;
  const heading = path.kind === "Category"
    ? element("div", { class: "category-card-title" },
      element("span", { class: "category-dot " + path.title.toLowerCase(), "aria-hidden": "true" }),
      element("h3", {}, path.title))
    : element("div", {}, category(path), element("h3", {}, path.title));
  return element("a", { class: "path-card", href: pathUrl(path) },
    element("div", { class: "card-top" }, heading, pathImage(path, "card-path-logo")),
    element("div", { class: "card-footer" },
      element("div", { class: "card-meta" },
        element("span", {}, chooseLabel(total, "module", "modules")),
        element("span", {}, done + "/" + total + " read")),
      progressBar(done, total)));
}

function goToPathList(event) {
  event.preventDefault();
  byId("learning-paths").scrollIntoView();
}

function renderHome() {
  const recent = modulesById.get(progress.recent);
  const firstAction = recent
    ? element("a", { class: "button primary", href: moduleUrl(recent.module) }, "Continue reading")
    : element("a", { class: "button primary", href: "#learning-paths" }, "Browse paths");
  if (!recent) firstAction.addEventListener("click", goToPathList);
  const filterButtons = filters.map(([filter, label]) => {
    const button = element("button", {
      class: "filter", type: "button", "aria-pressed": String(activeFilter === filter),
    }, label);
    button.addEventListener("click", () => {
      activeFilter = filter;
      render();
      const selected = document.querySelector('.filter[aria-pressed="true"]');
      selected?.focus({ preventScroll: true });
    });
    return button;
  });
  const modules = [...modulesById.values()];
  const unique = new Set(modules.map(({ module }) => module.course));
  const complete = [...unique].filter((course) => progress.completed.has(course)).length;
  const paths = library.filter((path) => path.kind !== "Category");
  const categories = library.filter((path) => path.kind === "Category");
  const cardPaths = paths.filter((path) => activeFilter === "all" || path.kind === activeFilter);
  content.append(
    element("section", { class: "hero", "aria-labelledby": "home-title" },
      element("div", { class: "hero-art", "aria-hidden": "true" }),
      element("div", { class: "hero-copy" },
        element("div", { class: "hero-kicker" }, "HTB Academy"),
        element("h1", { id: "home-title" }, "Study library"),
        element("p", {}, "Browse all locally saved modules and learning paths, with their original images and code."),
        firstAction)),
    element("div", { class: "stats" },
      [[paths.length, "Learning paths"], [unique.size, "Unique modules"], [complete, "Modules read"]].map(([value, name]) =>
        element("div", { class: "stat" }, element("strong", {}, int.format(value)), element("span", {}, name)))),
    element("section", { class: "category-section", "aria-labelledby": "categories-title" },
      element("div", { class: "section-bar" }, element("h2", { id: "categories-title" }, "Module categories")),
      element("div", { class: "category-grid" }, categories.map(pathCard))),
    element("section", { id: "learning-paths", "aria-labelledby": "paths-title" },
      element("div", { class: "section-bar" }, element("h2", { id: "paths-title" }, "Learning paths"),
        element("div", { class: "filters", role: "group", "aria-label": "Filter paths" }, filterButtons)),
      element("div", { class: "path-grid" }, cardPaths.map(pathCard))),
  );
}

function crumbs(path, inReader) {
  return element("nav", { class: "crumbs", "aria-label": "Breadcrumb" },
    element("a", { href: "#" }, "Library"), element("span", { "aria-hidden": "true" }, "/"),
    inReader ? element("a", { href: pathUrl(path) }, path.title) : element("span", {}, path.title));
}

function moduleNumber(module) {
  return module.position === null ? "–" : String(module.position).padStart(2, "0");
}

function moduleRow(path, module, showPath = false) {
  const done = progress.completed.has(module.course);
  return element("a", { class: "module-row", href: moduleUrl(module) },
    module.position === null
      ? element("span", { class: "module-number unnumbered", "aria-hidden": "true" }, "·")
      : element("span", { class: "module-number", "aria-hidden": "true" }, moduleNumber(module)),
    element("span", { class: "module-name" }, module.title,
      showPath ? element("small", {}, path.title) : null),
    done ? element("span", { class: "status-tag read" }, "Read") : null);
}

function renderPath(path) {
  const done = countCompleted(path);
  const recent = path.modules.find((module) => module.id === progress.recent);
  const next = recent || path.modules.find((module) => !progress.completed.has(module.course));
  content.append(
    crumbs(path, false),
    element("section", { class: "path-head" },
      element("div", {}, category(path), element("h1", {}, path.title),
        element("p", {}, chooseLabel(path.modules.length, "module", "modules") + " · " + done + " read"),
        progressBar(done, path.modules.length)),
      pathImage(path, "path-head-logo")),
    element("div", { class: "section-bar" }, element("h2", {}, "Modules"),
      next ? element("a", { class: "button primary", href: moduleUrl(next) }, recent ? "Continue reading" : "Start reading") : null),
    element("div", { class: "module-list" }, path.modules.map((module) => moduleRow(path, module))),
  );
}

function renderSearch(query) {
  const words = query.toLowerCase().split(/\s+/);
  const matches = (text) => words.every((word) => text.toLowerCase().includes(word));
  const paths = library.filter((path) => matches(path.title));
  const modules = [...modulesById.values()].filter(({ module }) => matches(module.title));
  content.append(element("div", { class: "search-results" },
    element("h1", {}, "Search results"),
    element("p", { class: "search-summary", role: "status" },
      chooseLabel(paths.length, "group", "groups") + " · " + chooseLabel(modules.length, "module entry", "module entries")),
    paths.length ? element("section", {}, element("h2", {}, "Paths and categories"),
      element("div", { class: "path-grid" }, paths.map(pathCard))) : null,
    modules.length ? element("section", {}, element("h2", {}, "Modules"),
      element("div", { class: "module-list" }, modules.map(({ path, module }) => moduleRow(path, module, true)))) : null,
    !paths.length && !modules.length ? element("p", { class: "state-message" }, "No matches. Try a different path or module name.") : null,
  ));
}

function imageDestination(module, raw) {
  const matched = /^(?:\.\/)?images\/([^/]+)$/i.exec(raw || "");
  if (!matched) return null;
  try {
    const file = decodeURIComponent(matched[1]);
    if (/[/\\:\u0000-\u001f]/.test(file) || file === "." || file === "..") return null;
    return [...module.directory, "images", file].map(encodeURIComponent).join("/");
  } catch {
    return null;
  }
}

function showImage(source, description) {
  const image = viewer.querySelector("img");
  image.src = source;
  image.alt = description;
  viewer.showModal();
}

function handleImages(markdown, module) {
  markdown.querySelectorAll("img").forEach((image) => {
    const target = imageDestination(module, image.getAttribute("src"));
    const unavailable = () => element("span", { class: "image-note" },
      image.alt ? "Image unavailable · " + image.alt : "Image unavailable");
    if (!target) {
      image.replaceWith(unavailable());
      return;
    }
    image.loading = "lazy";
    image.decoding = "async";
    image.tabIndex = 0;
    image.addEventListener("error", () => image.replaceWith(unavailable()), { once: true });
    image.addEventListener("click", (event) => {
      event.preventDefault();
      showImage(target, image.alt);
    });
    image.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        showImage(target, image.alt);
      }
    });
    image.src = target;
  });
}

function headingId(value) {
  return value.trim().toLowerCase().replace(/[^\p{L}\p{N}\s-]/gu, "").replace(/\s+/g, "-");
}

function setHeadings(markdown, toc) {
  const nav = element("nav", { "aria-label": "On this page" });
  const seen = new Map();
  markdown.querySelectorAll("h1,h2,h3").forEach((heading) => {
    const slug = headingId(heading.textContent) || "section";
    const sequence = (seen.get(slug) || 0) + 1;
    seen.set(slug, sequence);
    heading.id = "note-heading-" + slug + (sequence > 1 ? "-" + sequence : "");
    const link = element("a", { href: "#" + heading.id, class: heading.tagName === "H3" ? "subheading" : "" }, heading.textContent);
    link.addEventListener("click", (event) => {
      event.preventDefault();
      heading.scrollIntoView();
    });
    nav.append(link);
  });
  toc.hidden = !nav.children.length;
  if (!toc.hidden) toc.replaceChildren(element("summary", {}, "On this page"), nav);
}

function handleLinks(markdown, path) {
  markdown.querySelectorAll("a[href]").forEach((link) => {
    const raw = link.getAttribute("href");
    if (raw.startsWith("#")) {
      link.addEventListener("click", (event) => {
        event.preventDefault();
        let label;
        try {
          label = decodeURIComponent(raw.slice(1));
        } catch {
          return;
        }
        byId("note-heading-" + headingId(label))?.scrollIntoView();
      });
      return;
    }
    let url;
    try {
      url = new URL(raw, "https://academy.hackthebox.com/");
    } catch {
      link.removeAttribute("href");
      return;
    }
    if (url.protocol !== "https:" && url.protocol !== "http:") {
      link.removeAttribute("href");
      return;
    }
    const course = url.hostname === "academy.hackthebox.com"
      ? /^\/(?:app\/)?module\/(\d+)(?:\/|$)/.exec(url.pathname)
      : null;
    const local = course && (path.modules.find((module) => module.course === course[1])
      || [...modulesById.values()].find(({ module }) => module.course === course[1])?.module);
    if (local) {
      link.href = moduleUrl(local);
    } else {
      link.href = url.href;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
    }
  });
}

function sourceMarkdown(text, path, module, article, toc) {
  const html = parser.render(text.replace(/^<!-- htb-academy-module: \d+ -->\s*/, ""));
  const sanitized = DOMPurify.sanitize(html, {
    RETURN_DOM_FRAGMENT: true,
    USE_PROFILES: { html: true },
    FORBID_TAGS: ["style", "iframe", "video", "audio", "object", "form", "input", "button", "dialog"],
    FORBID_ATTR: ["style", "srcset", "id", "name", "target", "autofocus", "class", "tabindex"],
  });
  handleImages(sanitized, module);
  article.replaceChildren(sanitized);
  handleLinks(article, path);
  setHeadings(article, toc);
  article.querySelectorAll("table").forEach((table) => {
    const wrap = element("div", { class: "table-wrap", tabindex: "0", role: "region", "aria-label": "Table" });
    table.before(wrap);
    wrap.append(table);
  });
}

function loadMarkdown(module) {
  const key = module.content;
  if (chunks.has(key)) return Promise.resolve(chunks.get(key));
  if (!pendingChunks.has(key)) {
    const load = new Promise((resolve, reject) => {
      const script = element("script", { src: "Library/data/" + key + ".js" });
      script.addEventListener("load", () => {
        script.remove();
        if (chunks.has(key)) resolve(chunks.get(key));
        else reject(new Error("Local Markdown index is missing"));
      }, { once: true });
      script.addEventListener("error", () => {
        script.remove();
        reject(new Error("Local Markdown index could not be loaded"));
      }, { once: true });
      document.head.append(script);
    });
    pendingChunks.set(key, load.finally(() => pendingChunks.delete(key)));
  }
  return pendingChunks.get(key);
}

function renderReader(path, module, version) {
  const article = element("article", { class: "markdown", "aria-label": module.title },
    element("p", { role: "status" }, "Loading module…"));
  const toc = element("details", { class: "toc", hidden: "" });
  toc.open = window.matchMedia("(min-width: 1111px)").matches;
  const marks = [element("button", { type: "button", disabled: "" }), element("button", { type: "button", disabled: "" })];
  const updateMarks = () => {
    const done = progress.completed.has(module.course);
    for (const mark of marks) {
      mark.classList.add("button", "read-toggle");
      mark.classList.toggle("done", done);
      mark.setAttribute("aria-pressed", String(done));
      mark.replaceChildren(element("span", { class: "read-icon", "aria-hidden": "true" }),
        done ? "Marked as read" : "Mark as read");
    }
  };
  updateMarks();
  for (const mark of marks) {
    mark.addEventListener("click", () => {
      if (progress.completed.has(module.course)) progress.completed.delete(module.course);
      else progress.completed.add(module.course);
      saveProgress();
      updateMarks();
      mark.classList.remove("read-pop");
      requestAnimationFrame(() => mark.classList.add("read-pop"));
    });
    mark.addEventListener("animationend", (event) => {
      if (event.animationName === "read-pop") mark.classList.remove("read-pop");
    });
  }
  const position = path.modules.indexOf(module);
  const previous = path.modules[position - 1];
  const next = path.modules[position + 1];
  content.append(crumbs(path, true),
    element("div", { class: "reader-grid" },
      element("section", { class: "reader" },
        element("header", { class: "reader-title" },
          element("div", {},
            element("span", { class: "category" }, module.position === null ? path.title : "Module " + moduleNumber(module)),
            element("h1", {}, module.title)),
          marks[0]),
        article,
        element("nav", { class: "reader-actions", "aria-label": "Module navigation" },
          element("a", { class: "button", href: previous ? moduleUrl(previous) : pathUrl(path) }, previous ? "Previous module" : "All modules"),
          element("div", { class: "reader-actions-next" }, marks[1],
            next ? element("a", { class: "button primary", href: moduleUrl(next) }, "Next module") : null))),
      toc),
  );
  loadMarkdown(module)
    .then((text) => {
      if (version !== renderVersion) return;
      sourceMarkdown(text, path, module, article, toc);
      marks.forEach((mark) => { mark.disabled = false; });
      progress.recent = module.id;
      saveProgress();
    })
    .catch(() => {
      if (version === renderVersion) article.replaceChildren(element("p", { class: "state-message" }, "The Markdown file could not be opened."));
    });
}

function render(scroll = false) {
  const version = ++renderVersion;
  const route = currentRoute();
  const query = search.value.trim();
  document.title = (query ? "Search" : route.module?.title || route.path?.title || "HTB Study Library")
    + (!query && route.view === "home" ? "" : " • Study Library");
  content.replaceChildren();
  paintSidebar(route, query);
  if (query) renderSearch(query);
  else if (route.view === "path") renderPath(route.path);
  else if (route.view === "read") renderReader(route.path, route.module, version);
  else renderHome();
  if (scroll) window.scrollTo(0, 0);
}

function toggleMenu(open) {
  sidebar.classList.toggle("open", open);
  menu.setAttribute("aria-expanded", String(open));
}

document.querySelector(".search").addEventListener("submit", (event) => event.preventDefault());
search.addEventListener("input", () => render(true));
document.querySelector(".skip").addEventListener("click", (event) => {
  event.preventDefault();
  content.focus();
});
document.querySelectorAll(".brand, .sidebar-home").forEach((link) => {
  link.addEventListener("click", () => {
    search.value = "";
    if (currentRoute().view === "home") render(true);
    toggleMenu(false);
  });
});
menu.addEventListener("click", () => toggleMenu(!sidebar.classList.contains("open")));
document.addEventListener("click", (event) => {
  const link = event.target.closest("a[href^='#/']");
  if (link && link.hash === location.hash && search.value.trim()) {
    search.value = "";
    toggleMenu(false);
    render(true);
  }
});
window.addEventListener("hashchange", () => {
  search.value = "";
  toggleMenu(false);
  const route = currentRoute();
  if (route.path && route.path.kind !== "Category") expandedPaths.add(route.path.id);
  render(true);
});
document.addEventListener("keydown", (event) => {
  if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "k") {
    event.preventDefault();
    search.focus();
    search.select();
  }
  if (event.key === "Escape" && document.activeElement === search) {
    search.value = "";
    render(true);
  }
});
viewer.addEventListener("click", (event) => {
  if (event.target === viewer) viewer.close();
});
viewer.addEventListener("close", () => viewer.querySelector("img").removeAttribute("src"));

if (Array.isArray(window.studyLibrary?.groups) && window.studyLibrary.groups.length) {
  library = window.studyLibrary.groups;
  pathsById = new Map(library.map((path) => [path.id, path]));
  modulesById = new Map(library.flatMap((path) => path.modules.map((module) => [module.id, { path, module }])));
  const initial = currentRoute();
  if (initial.path && initial.path.kind !== "Category") expandedPaths.add(initial.path.id);
  render();
} else {
  content.replaceChildren(element("p", { class: "state-message" },
    "The library index could not be loaded. Open index.html from the extracted HTB Academy folder."));
}
