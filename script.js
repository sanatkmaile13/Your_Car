// script.js - makes the page interactive.
// The car data is in cars.js (array called "cars").

// ---------- 1. Helper: show a price with its currency symbol ----------
function formatPrice(car) {
  if (car.price === null) return "Price on request";
  // Intl.NumberFormat is built into JavaScript and adds the symbol and commas
  return new Intl.NumberFormat("en-US", { style: "currency", currency: car.currency, maximumFractionDigits: 0 }).format(car.price);
}

// ---------- 2. Show the cars on the page ----------
function showCars(list) {
  const box = document.getElementById("carList");
  box.innerHTML = "";                         // clear old cards

  if (list.length === 0) {
    box.innerHTML = "<p>No cars found.</p>";
    return;
  }

  // loop through every car and build one card (HTML text) for it
  list.forEach(function (car) {
    box.innerHTML += `
      <div class="card">
        <img src="${car.image}" alt="${car.name}">
        <div class="card-body">
          <h3>${car.name} (${car.year})</h3>
          <p class="price">${formatPrice(car)}</p>
          <p><b>Horsepower:</b> ${car.hp} hp</p>
          <p><b>Car type:</b> ${car.type}</p>
          <p><b>Tank capacity:</b> ${car.tank}</p>
          <p><b>Engine type:</b> ${car.engine}</p>
          <p><b>Seat capacity:</b> ${car.seats}</p>
        </div>
      </div>`;
  });
}

// ---------- 3. Search, filter and sort ----------
function updateList() {
  const text = document.getElementById("searchBox").value.toLowerCase();
  const type = document.getElementById("typeFilter").value;
  const sort = document.getElementById("sortBox").value;

  // filter(): keep only the cars that match the search text and type
  let result = cars.filter(function (car) {
    const nameMatch = car.name.toLowerCase().includes(text);
    const typeMatch = (type === "All") || (car.type === type);
    return nameMatch && typeMatch;
  });

  // sort(): order the list
  if (sort === "hp") {
    result.sort((a, b) => b.hp - a.hp);                       // biggest hp first
  } else if (sort === "priceLow") {
    // note: prices are in different currencies, so this is only a simple demo sort
    result = result.filter(c => c.price !== null).sort((a, b) => a.price - b.price);
  }

  showCars(result);
}

// fill the "type" dropdown using the types found in the data (no duplicates)
const types = [...new Set(cars.map(car => car.type))];
types.forEach(function (t) {
  document.getElementById("typeFilter").innerHTML += `<option value="${t}">${t}</option>`;
});

// run updateList whenever the user types or changes a dropdown
document.getElementById("searchBox").addEventListener("input", updateList);
document.getElementById("typeFilter").addEventListener("change", updateList);
document.getElementById("sortBox").addEventListener("change", updateList);

// ---------- 4. Compare two cars ----------
// fill both dropdowns with car names (value = position in the array)
cars.forEach(function (car, index) {
  const option = `<option value="${index}">${car.name}</option>`;
  document.getElementById("carA").innerHTML += option;
  document.getElementById("carB").innerHTML += option;
});
document.getElementById("carB").value = 1;     // start with two different cars

// one table row. "higherIsBetter" decides which value turns green.
function row(label, a, b, unit, higherIsBetter) {
  let classA = "", classB = "";
  if (higherIsBetter !== undefined && a !== null && b !== null && a !== b) {
    const aWins = higherIsBetter ? a > b : a < b;
    classA = aWins ? "better" : "";
    classB = aWins ? "" : "better";
  }
  const show = v => (v === null ? "N/A" : v + unit);
  return `<tr><th>${label}</th><td class="${classA}">${show(a)}</td><td class="${classB}">${show(b)}</td></tr>`;
}

function compareCars() {
  const a = cars[document.getElementById("carA").value];
  const b = cars[document.getElementById("carB").value];

  document.getElementById("compareResult").innerHTML = `
    <table>
      <tr><th>Feature</th><th>${a.name}</th><th>${b.name}</th></tr>
      <tr><th>Price</th><td>${formatPrice(a)}</td><td>${formatPrice(b)}</td></tr>
      ${row("Year", a.year, b.year, "")}
      ${row("Car type", a.type, b.type, "")}
      ${row("Engine type", a.engine, b.engine, "")}
      ${row("Horsepower", a.hp, b.hp, " hp", true)}
      ${row("Top speed", a.speed, b.speed, " km/h", true)}
      ${row("0-100 km/h", a.accel, b.accel, " s", false)}
      ${row("Tank capacity", a.tank, b.tank, "")}
      ${row("Seat capacity", a.seats, b.seats, "", true)}
    </table>
    <p style="margin-top:10px;color:#aaa">Green = better value. Prices are in different currencies, so they are not compared.</p>`;
}
document.getElementById("compareBtn").addEventListener("click", compareCars);

// ---------- 5. Run when the page opens ----------
showCars(cars);
compareCars();
