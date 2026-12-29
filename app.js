
"use strict";

// ==========================================
// 1. AYARLAR
// ==========================================

const EXCEL_URL = "./ders_havuzu.xlsx";

let tumDersler = [];
let secilenDersler = [];
let aktifSertifika = "";


// ==========================================
// 2. HTML ELEMENTLERİ
// ==========================================

const form = document.getElementById("dilekceForm");
const sertifikaSelect = document.getElementById("sertifikaSelect");
const dersAramaAlani = document.getElementById("dersAramaAlani");
const dersKodu = document.getElementById("dersKodu");
const aramaSonucu = document.getElementById("aramaSonucu");
const eklenenDersler = document.getElementById("eklenenDersler");
const dersSayisi = document.getElementById("dersSayisi");
const veriDurumu = document.getElementById("veriDurumu");
const dilekceOutput = document.getElementById("dilekceOutput");


// ==========================================
// 3. EXCEL YÜKLEME
// ==========================================

async function dersHavuzunuYukle() {

    try {

        durumGoster("Ders havuzu yükleniyor...");

        const response = await fetch(
            EXCEL_URL + "?v=" + Date.now(),
            { cache: "no-store" }
        );

        if (!response.ok) {
            throw new Error("Excel dosyası bulunamadı: " + response.status);
        }

        const buffer = await response.arrayBuffer();

        const workbook = XLSX.read(buffer, {
            type: "array"
        });

        const sheet = workbook.Sheets["Dersler"];

        if (!sheet) {
            throw new Error("Excel sayfasının adı Dersler olmalıdır.");
        }

        const rows = XLSX.utils.sheet_to_json(sheet, {
            defval: ""
        });
        
        tumDersler = rows.map(row => ({
    sertifikaKodu: String(row["Sertifika Kodu"] ?? "").trim(),
    sertifikaAdi: String(row["Sertifika Adı"] ?? "").trim(),
    dersKodu: String(row["Ders Kodu"] ?? "").trim(),
    dersAdi: String(row["Ders Adı"] ?? "").trim()
})).filter(d =>
    d.sertifikaKodu &&
    d.sertifikaAdi &&
    d.dersKodu &&
    d.dersAdi
);

        if (tumDersler.length === 0) {
            throw new Error("Excel içerisinde geçerli ders bulunamadı.");
        }

        sertifikalariOlustur();

        sertifikaSelect.disabled = false;

        durumGoster("Ders havuzu başarıyla yüklendi.");

    } catch (error) {

        console.error("Excel yükleme hatası:", error);

        durumGoster("HATA: " + error.message);

    }

}


// ==========================================
// 4. DURUM MESAJI
// ==========================================

function durumGoster(mesaj) {

    veriDurumu.textContent = mesaj;

}


// ==========================================
// 5. SERTİFİKALARI LİSTELE
// ==========================================

function sertifikalariOlustur() {

    const sertifikalar = new Map();

    tumDersler.forEach(ders => {

        if (sertifikalar.has(ders.sertifikaKodu) &&
            sertifikalar.get(ders.sertifikaKodu) !== ders.sertifikaAdi) {
            throw new Error("Aynı sertifika kodunda farklı sertifika adları var.");
        }

        sertifikalar.set(
            ders.sertifikaKodu,
            ders.sertifikaAdi
        );

    });

    sertifikaSelect.innerHTML =
        '<option value="">-- Sertifika Seçiniz --</option>';

    [...sertifikalar.entries()]
        .sort((a, b) => a[1].localeCompare(b[1], "tr"))
        .forEach(([kod, ad]) => {

            const option = document.createElement("option");

            option.value = kod;
            option.textContent = ad;

            sertifikaSelect.appendChild(option);

        });

}


// ==========================================
// 6. SERTİFİKA SEÇİMİ
// ==========================================

sertifikaSelect.addEventListener("change", function() {

    aktifSertifika = this.value;

    secilenDersler = [];

    dersKodu.value = "";
    aramaSonucu.innerHTML = "";

    dersleriGoster();

    dilekceOutput.hidden = true;

    dersAramaAlani.hidden = !aktifSertifika;

    if (aktifSertifika) {
        dersKodu.focus();
    }

});


// ==========================================
// 7. DERS ARAMA
// ==========================================

function dersAra(arananKod) {

    aramaSonucu.innerHTML = "";

    const aranan = String(arananKod)
        .trim()
        .replace(/\s+/g, "")
        .toUpperCase();

    if (!aranan || !aktifSertifika) return;
   
    const bulunanlar = tumDersler.filter(ders => {

        const excelSertifika = String(ders.sertifikaKodu).trim();

        const excelDersKodu = String(ders.dersKodu)
            .trim()
            .replace(/\s+/g, "")
            .toUpperCase();

        return (
            excelSertifika === String(aktifSertifika).trim() &&
            excelDersKodu.includes(aranan)
        );

    });

    if (bulunanlar.length === 0) {

        aramaSonucu.textContent = "Eşleşen ders bulunamadı.";

        return;

    }

    bulunanlar.forEach(ders => {

        const kart = document.createElement("div");
        kart.className = "course-card";

        const bilgi = document.createElement("span");

        bilgi.textContent =
            ders.dersKodu + " - " + ders.dersAdi;

        const buton = document.createElement("button");

        buton.type = "button";

        const eklendi = secilenDersler.some(
            d => d.dersKodu === ders.dersKodu
        );

        buton.textContent = eklendi ? "Eklendi" : "Ders Ekle";
        buton.disabled = eklendi;

        buton.addEventListener("click", function() {
            dersEkle(ders);
        });

        kart.appendChild(bilgi);
        kart.appendChild(buton);

        aramaSonucu.appendChild(kart);

    });

}


dersKodu.addEventListener("input", function() {
    dersAra(this.value);
});



// ==========================================
// 8. DERS EKLE
// ==========================================

function dersEkle(ders) {

    const mevcut = secilenDersler.some(
        d => d.dersKodu === ders.dersKodu
    );

    if (mevcut) return;

    secilenDersler.push({
        dersKodu: ders.dersKodu,
        dersAdi: ders.dersAdi
    });

    dersKodu.value = "";
    aramaSonucu.innerHTML = "";

    dersleriGoster();

    dersKodu.focus();

}


// ==========================================
// 9. EKLENEN DERSLERİ GÖSTER
// ==========================================

function dersleriGoster() {

    eklenenDersler.innerHTML = "";

    dersSayisi.textContent = secilenDersler.length;

    if (secilenDersler.length === 0) {

        eklenenDersler.textContent = "Henüz ders eklenmedi.";

        return;

    }

    secilenDersler.forEach((ders, index) => {

        const satir = document.createElement("div");

        satir.className = "selected-course";

        const bilgi = document.createElement("span");

        bilgi.textContent =
            `${index + 1}) ${ders.dersKodu} - ${ders.dersAdi}`;

        const sil = document.createElement("button");

        sil.type = "button";
        sil.textContent = "Sil";

        sil.addEventListener("click", function() {

            secilenDersler.splice(index, 1);

            dersleriGoster();

        });

        satir.appendChild(bilgi);
        satir.appendChild(sil);

        eklenenDersler.appendChild(satir);

    });

}


// ==========================================
// 10. AKADEMİK YIL VE DÖNEM
// ==========================================

function akademikDonemHesapla() {

    const tarih = new Date();

    const ay = tarih.getMonth() + 1;
    const yil = tarih.getFullYear();

    const donem = (ay >= 2 && ay <= 7)
        ? "BAHAR"
        : "GÜZ";

    const akademikYil = donem === "BAHAR"
        ? `${yil - 1}-${yil}`
        : `${yil}-${yil + 1}`;

    return { akademikYil, donem };

}


// ==========================================
// 11. TELEFON FORMATLAMA
// ==========================================

function formatTelefon(text) {

    let num = text.replace(/\D/g, "");

    if (num.startsWith("90") && num.length === 12) {
        num = num.substring(2);
    }

    if (num.startsWith("0")) {
        num = num.substring(1);
    }

    if (num.length === 10) {
        return `(${num.substring(0, 3)}) ${num.substring(3, 6)} ${num.substring(6)}`;
    }

    return text;

}


// ==========================================
// 12. DİLEKÇE OLUŞTUR
// ==========================================

form.addEventListener("submit", function(e) {

    e.preventDefault();

    if (!aktifSertifika) {
        alert("Lütfen sertifika seçiniz.");
        return;
    }

    if (secilenDersler.length === 0) {
        alert("Lütfen en az bir ders ekleyiniz.");
        return;
    }

    const ad = document.getElementById("ad").value.trim();
    const soyad = document.getElementById("soyad").value.trim();
    const numara = document.getElementById("numara").value.trim();
    const telefon = document.getElementById("telefon").value.trim();
    const emailUser = document.getElementById("emailUser").value.trim();
    const email = emailUser + "@std.yildiz.edu.tr";

    const bolum = document.getElementById("bolumSelect").value;

    const sertifika = tumDersler.find(
        d => d.sertifikaKodu === aktifSertifika
    );

    const akademik = akademikDonemHesapla();

    const tarih = new Date();

    document.getElementById("outAkademikYil").textContent =
        akademik.akademikYil;

    document.getElementById("outDonem").textContent =
        akademik.donem;

    document.getElementById("outBolum").textContent =
        bolum;

    document.getElementById("outSertifikaAdi").textContent =
        sertifika.sertifikaAdi;

    document.getElementById("outAdSoyad").textContent =
    "Adı-Soyadı: " + ad + " " + soyad;

document.getElementById("outNo").textContent =
    "Öğrenci No: " + numara;

document.getElementById("outTelefon").textContent =
    "Cep Tel: " + formatTelefon(telefon);

    document.getElementById("outEmail").textContent =
        "E-posta: " + email;

    document.getElementById("outTarih").textContent =
        "Tarih: " + tarih.toLocaleDateString("tr-TR");

    document.getElementById("outEpostaNotu").textContent =
        `Bu belge ${email} adresinden bölüme iletilmiştir.`;

    // Dersleri 1), 2), 3) biçiminde yaz

    const dersAlani = document.getElementById("outDersler");

    dersAlani.innerHTML = "";

    secilenDersler.forEach((ders, index) => {

        const satir = document.createElement("p");

        satir.textContent =
            `${index + 1}) ${ders.dersKodu} - ${ders.dersAdi}`;

        dersAlani.appendChild(satir);

    });

    dilekceOutput.hidden = false;

    dilekceOutput.scrollIntoView({
        behavior: "smooth"
    });

});


// ==========================================
// 13. PDF İNDİR
// ==========================================




document.getElementById("downloadBtn")
.addEventListener("click", async function() {

    const buton = this;
    const indirmeAlani = document.getElementById("downloadBtnDiv");

    const ad = document.getElementById("ad").value.trim();
    const soyad = document.getElementById("soyad").value.trim();

    const input = document.getElementById("dilekceOutput");

    buton.disabled = true;
    buton.textContent = "PDF hazırlanıyor...";
    indirmeAlani.style.display = "none";

    let kopya = null;

    try {

        // Dilekçenin PDF için bağımsız kopyasını oluştur
        kopya = input.cloneNode(true);

        kopya.removeAttribute("hidden");
        kopya.classList.add("pdf-export");

        kopya.style.position = "fixed";
        kopya.style.left = "-10000px";
        kopya.style.top = "0";
        kopya.style.display = "block";

        document.body.appendChild(kopya);

        // PDF için görsel oluştur
        const canvas = await html2canvas(kopya, {
            scale: 2,
            useCORS: true,
            backgroundColor: "#FFFFFF",
            letterRendering: true,
            windowWidth: 1200
        });

        const imgData = canvas.toDataURL("image/jpeg", 0.95);

        const { jsPDF } = window.jspdf;

        const pdf = new jsPDF("p", "mm", "a4");

        const pdfWidth = 190;
        const pdfHeight = 277;

        // Sabit puntoyu koru, yalnızca taşma varsa küçült
        const pxToMm = 25.4 / 96;

        let imgWidth = canvas.width * pxToMm / 2;
        let imgHeight = canvas.height * pxToMm / 2;

        const scale = Math.min(
            1,
            pdfWidth / imgWidth,
            pdfHeight / imgHeight
        );

        imgWidth *= scale;
        imgHeight *= scale;

        const x = (210 - imgWidth) / 2;
        const y = 10;

        pdf.addImage(
            imgData,
            "JPEG",
            x,
            y,
            imgWidth,
            imgHeight
        );

        pdf.save(`${ad}_${soyad}_Sertifika_Dilekcesi.pdf`);

    } catch (error) {

        console.error("PDF oluşturma hatası:", error);
        alert("PDF oluşturulamadı.");

    } finally {

        if (kopya && kopya.parentNode) {
            kopya.remove();
        }

        indirmeAlani.style.display = "block";
        buton.disabled = false;
        buton.textContent = "📥 PDF Olarak İndir";

    }

});


// ==========================================
// 14. BAŞLANGIÇ
// ==========================================

dersHavuzunuYukle();
