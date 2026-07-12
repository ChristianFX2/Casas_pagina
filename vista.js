const params = new URLSearchParams(window.location.search);
const requestedId = Number(params.get("id"));
const venue = venues.find((item) => item.id === requestedId) || venues[0];

document.title = `${venue.title} | Fiesta del Pulpo`;
document.getElementById("view-title").textContent = venue.title;
document.getElementById("view-summary").textContent = venue.description;
document.getElementById("summary-zone").textContent = venue.zone;
document.getElementById("summary-capacity").textContent = venue.capacityLabel;
document.getElementById("summary-type").textContent = venue.type;
document.getElementById("detail-zone").textContent = `${venue.zone} (${venue.district})`;
document.getElementById("detail-price").textContent = venue.verifiedPrice
  ? `${venue.price}${venue.priceIncludesFees ? " · incluye todas las tarifas" : ""}`
  : venue.price;
document.getElementById("detail-search").textContent = `${searchCriteria.checkIn} al ${searchCriteria.checkOut} · ${searchCriteria.guests} huéspedes`;
document.getElementById("detail-capacity").textContent = venue.capacityLabel;
document.getElementById("detail-status").textContent = venue.statusLabel;
document.getElementById("detail-verified-at").textContent = searchCriteria.verifiedAt;
document.getElementById("detail-alert").textContent = venue.alert;

const detailLink = document.getElementById("detail-link");
detailLink.href = venue.searchUrl;
detailLink.textContent = venue.cta;

const infoPanel = document.querySelector(".info-panel");
infoPanel.classList.add(`status-${venue.availabilityStatus}`);

const gallery = document.getElementById("gallery");
document.getElementById("gallery-count").textContent = `${venue.photoCount} fotos`;

for (const [index, imageUrl] of venue.gallery.entries()) {
  const figure = document.createElement("figure");
  figure.className = "gallery-item";

  const image = document.createElement("img");
  image.alt = `Foto ${index + 1} de ${venue.title}`;
  image.loading = index < 2 ? "eager" : "lazy";
  image.decoding = "async";
  image.addEventListener("load", () => figure.classList.add("is-loaded"), { once: true });
  image.addEventListener("error", () => figure.remove(), { once: true });
  image.src = imageUrl;

  figure.appendChild(image);
  gallery.appendChild(figure);

  if (image.complete && image.naturalWidth > 0) {
    figure.classList.add("is-loaded");
  }
}
