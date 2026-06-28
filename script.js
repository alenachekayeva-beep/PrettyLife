const CATEGORIES = [
  "Pretty Face",
  "Pretty Clothing",
  "Pretty Travel",
  "Pretty Home",
  "Pretty technology"
];

const fallbackProducts = [
  {
    category: "Pretty Face",
    name: "Pink Lip Oil",
    image: "images/lip-oil.svg",
    description: "Glossy, hydrating lip oil for an everyday pretty look.",
    link: "https://www.amazon.de/?tag=YOURTAG-21",
    featured: "Yes"
  },
  {
    category: "Pretty Clothing",
    name: "Cozy Pink Lounge Set",
    image: "images/lounge-set.svg",
    description: "Soft matching set for cute, comfortable days at home or while traveling.",
    link: "https://www.amazon.de/?tag=YOURTAG-21",
    featured: "Yes"
  },
  {
    category: "Pretty Travel",
    name: "Pastel Packing Cubes",
    image: "images/packing-cubes.svg",
    description: "Keep your suitcase organized and Pinterest-pretty on every trip.",
    link: "https://www.amazon.de/?tag=YOURTAG-21",
    featured: "Yes"
  },
  {
    category: "Pretty Home",
    name: "Cloud Vanity Mirror",
    image: "images/vanity-mirror.svg",
    description: "A sweet table mirror that makes your room feel more luxurious.",
    link: "https://www.amazon.de/?tag=YOURTAG-21",
    featured: "No"
  },
  {
    category: "Pretty technology",
    name: "Pink Phone Stand",
    image: "images/phone-stand.svg",
    description: "A cute desk essential for filming, studying, or scrolling hands-free.",
    link: "https://www.amazon.de/?tag=YOURTAG-21",
    featured: "No"
  }
];

let allProducts = [];
let activeCategory = "All";

document.getElementById("year").textContent = new Date().getFullYear();

function normalizeRow(row) {
  return {
    category: (row["Category"] || "").trim(),
    name: (row["Product Name"] || "").trim(),
    image: (row["Image File"] || "").trim(),
    description: (row["Description"] || "").trim(),
    link: (row["Amazon Link"] || "").trim(),
    featured: (row["Featured"] || "No").trim()
  };
}

async function loadProducts() {
  try {
    if (!window.XLSX) throw new Error("XLSX library not loaded.");
    const response = await fetch("Products.xlsx", { cache: "no-store" });
    if (!response.ok) throw new Error("Products.xlsx could not be loaded.");
    const buffer = await response.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheetName], { defval: "" });
    const products = rows.map(normalizeRow).filter(p => p.name && p.link);
    allProducts = products.length ? products : fallbackProducts;
  } catch (error) {
    console.warn("Using fallback products:", error);
    allProducts = fallbackProducts;
  }

  renderCategoryPills();
  renderProducts();
}

function renderCategoryPills() {
  const container = document.getElementById("categoryPills");
  const buttons = ["All", ...CATEGORIES].map(category => {
    const btn = document.createElement("button");
    btn.className = "pill" + (category === activeCategory ? " active" : "");
    btn.textContent = category;
    btn.addEventListener("click", () => {
      activeCategory = category;
      renderCategoryPills();
      renderProducts();
    });
    return btn;
  });
  container.replaceChildren(...buttons);
}

function productMatches(product, query) {
  const text = `${product.category} ${product.name} ${product.description}`.toLowerCase();
  return text.includes(query.toLowerCase());
}

function createProductCard(product) {
  const article = document.createElement("article");
  article.className = "card" + (product.featured.toLowerCase() === "yes" ? " featured" : "");

  const imageWrap = document.createElement("div");
  imageWrap.className = "product-image-wrap";

  const img = document.createElement("img");
  img.className = "product-image";
  img.src = product.image || "images/placeholder.svg";
  img.alt = product.name;
  img.loading = "lazy";
  img.onerror = () => { img.src = "images/placeholder.svg"; };
  imageWrap.appendChild(img);

  const title = document.createElement("h3");
  title.textContent = product.name;

  const desc = document.createElement("p");
  desc.textContent = product.description;

  const link = document.createElement("a");
  link.className = "shop-link";
  link.href = product.link;
  link.target = "_blank";
  link.rel = "nofollow sponsored noopener";
  link.textContent = "Shop on Amazon ♡";

  article.append(imageWrap, title, desc, link);
  return article;
}

function renderProducts() {
  const query = document.getElementById("searchInput").value.trim();
  const root = document.getElementById("productSections");

  let filtered = allProducts.filter(product => {
    const categoryOk = activeCategory === "All" || product.category === activeCategory;
    const searchOk = !query || productMatches(product, query);
    return categoryOk && searchOk;
  });

  if (!filtered.length) {
    const empty = document.createElement("div");
    empty.className = "empty";
    empty.textContent = "No products found. Try another search or check your Products.xlsx spelling.";
    root.replaceChildren(empty);
    return;
  }

  const categoriesToShow = activeCategory === "All" ? CATEGORIES : [activeCategory];
  const blocks = [];

  categoriesToShow.forEach(category => {
    const products = filtered.filter(p => p.category === category);
    if (!products.length) return;

    const section = document.createElement("section");
    section.className = "category-block";
    section.id = category;

    const title = document.createElement("h2");
    title.className = "category-title";
    title.textContent = category === "Pretty technology" ? "Pretty Technology" : category;

    const grid = document.createElement("div");
    grid.className = "product-grid";
    products.forEach(product => grid.appendChild(createProductCard(product)));

    section.append(title, grid);
    blocks.push(section);
  });

  root.replaceChildren(...blocks);
}

document.getElementById("searchInput").addEventListener("input", renderProducts);
loadProducts();
