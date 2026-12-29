const dersAlani = document.getElementById("outDersler");

dersAlani.innerHTML = "";

secilenDersler.forEach((ders, index) => {

    const satir = document.createElement("p");

    satir.textContent =
        `${index + 1}) ${ders.dersKodu} - ${ders.dersAdi}`;

    dersAlani.appendChild(satir);

});