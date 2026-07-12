const grid = document.getElementById("views-grid");

for (const venue of venues) {
  const card = document.createElement("article");
  card.className = `view-card status-${venue.availabilityStatus}`;
  const capacity = venue.capacityLabel || `${venue.eventCapacity} huéspedes`;
  const price = venue.verifiedPrice || venue.price;
  card.innerHTML = `
    <div class="preview preview-${venue.id}" role="img" aria-label="Imagen de muestra de ${venue.title}">
      ${venue.image ? `<img src="${venue.image}" alt="${venue.title}" loading="lazy" decoding="async">` : ""}
    </div>
    <div class="card-body">
      <span class="card-zone">${venue.zone}</span>
      <h2>${venue.title}</h2>
      <p>${venue.description}</p>
      <div class="card-meta" aria-label="Datos rapidos">
        <span>${capacity}</span>
        <span>${price}</span>
        <span>${venue.photoCount} fotos</span>
      </div>
      <a class="button" href="vista.html?id=${venue.id}">Abrir informacion</a>
    </div>
  `;
  grid.appendChild(card);
}

const heroCount = document.getElementById("hero-count");
if (heroCount) {
  heroCount.textContent = venues.length;
}

const emptyCells = (3 - (venues.length % 3)) % 3;
for (let index = 0; index < emptyCells; index += 1) {
  const emptyCell = document.createElement("div");
  emptyCell.className = "empty-cell";
  emptyCell.setAttribute("aria-hidden", "true");
  grid.appendChild(emptyCell);
}
