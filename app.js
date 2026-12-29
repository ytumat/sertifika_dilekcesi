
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
        console.log("EXCEL SATIRLARI:", rows);
console.log("EXCEL SÜTUNLARI:", Object.keys(rows[0] || {}));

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
    console.log("ARANAN KOD:", aranan);
console.log("AKTİF SERTİFİKA:", aktifSertifika);
console.log("TÜM DERSLER:", tumDersler);
    console.log("İLK DERS:", tumDersler[0]);
console.log("AKTİF SERTİFİKA TİPİ:", typeof aktifSertifika);
console.log("EXCEL SERTİFİKA:", tumDersler[0]?.sertifikaKodu);
console.log("EXCEL DERS KODU:", tumDersler[0]?.dersKodu);

    console.log("Aktif sertifika:", aktifSertifika);
    console.log("Excel dersleri:", tumDersler);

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

    console.log("Bulunan dersler:", bulunanlar);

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

    const indirmeAlani =
        document.getElementById("downloadBtnDiv");

    buton.disabled = true;
    buton.textContent = "PDF hazırlanıyor...";

    indirmeAlani.hidden = true;

    try {

        const canvas = await html2canvas(dilekceOutput, {
            scale: 2,
            useCORS: true,
            backgroundColor: "#ffffff"
        });

        const pdf = new window.jspdf.jsPDF("p", "mm", "a4");

        const genislik = 190;
        const yukseklik = 277;

        const oran = canvas.width / genislik;

        const sayfaPiksel = Math.floor(yukseklik * oran);

        let y = 0;
        let sayfa = 0;

        while (y < canvas.height) {

            const parcaYukseklik = Math.min(
                sayfaPiksel,
                canvas.height - y
            );

            const parca = document.createElement("canvas");

            parca.width = canvas.width;
            parca.height = parcaYukseklik;

            parca.getContext("2d").drawImage(
                canvas,
                0, y,
                canvas.width, parcaYukseklik,
                0, 0,
                canvas.width, parcaYukseklik
            );

            if (sayfa > 0) pdf.addPage();

            pdf.addImage(
                parca.toDataURL("image/jpeg", 0.92),
                "JPEG",
                10,
                10,
                genislik,
                parcaYukseklik / oran
            );

            pdf.setFont("helvetica", "italic");
            pdf.setFontSize(7);
            pdf.setTextColor(150);

            pdf.text(
                "(Form No: FR-0606; Revizyon Tarihi:14.01.2014; Revizyon No:00)",
                10,
                292
            );

            y += parcaYukseklik;
            sayfa++;

        }

        const ad = document.getElementById("ad").value.trim();
        const soyad = document.getElementById("soyad").value.trim();

        pdf.save(`${ad}_${soyad}_Sertifika_Dilekcesi.pdf`);

    } catch (error) {

        console.error(error);

        alert("PDF oluşturulamadı.");

    } finally {

        indirmeAlani.hidden = false;

        buton.disabled = false;

        buton.textContent = "📥 PDF Olarak İndir";

    }

});


// ==========================================
// 14. BAŞLANGIÇ
// ==========================================

dersHavuzunuYukle();
