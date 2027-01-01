
"use strict";

// ==========================================
// 1. AYARLAR
// ==========================================

const EXCEL_URL = "./ders_havuzu.xlsx";

let tumDersler = [];
let secilenDersler = [];
let aktifSertifika = "";
let aktifBolum = "";
let aramaSecimleri = new Set();
const MAX_DERS = 10;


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
const alanSecimi = document.getElementById("alanSecimi");
const ekBilgiAlani = document.getElementById("ekBilgiAlani");
const ekBilgiLabel = document.getElementById("ekBilgiLabel");
const ekBilgi = document.getElementById("ekBilgi");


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
    bolum: String(row["Bölüm"] ?? "").trim(),
    sertifikaKodu: String(row["Sertifika Kodu"] ?? "").trim(),
    sertifikaAdi: String(row["Sertifika Adı"] ?? "").trim(),
    dersKodu: String(row["Ders Kodu"] ?? "").trim(),
    dersAdi: String(row["Ders Adı"] ?? "").trim(),
    esdegerGrup: String(row["Eşdeğer Grup"] ?? "").trim()
})).filter(d =>
    d.bolum &&
    d.sertifikaKodu &&
    d.sertifikaAdi &&
    d.dersKodu &&
    d.dersAdi
);

            if (tumDersler.length === 0) {
            throw new Error("Excel içerisinde geçerli ders bulunamadı.");
        }

        sertifikalariOlustur();

veriDurumu.hidden = true;
veriDurumu.textContent = "";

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
    veriDurumu.hidden = false;
}


// ==========================================
// 5. SERTİFİKALARI LİSTELE
// ==========================================

function sertifikalariOlustur() {

    sertifikaSelect.innerHTML = "";

    if (!aktifBolum) {

        sertifikaSelect.innerHTML =
            '<option value="">Önce bölümünüzü seçiniz.</option>';

        sertifikaSelect.disabled = true;

        return;
    }

    const sertifikalar = new Map();

    tumDersler
        .filter(ders => ders.bolum === aktifBolum)
        .forEach(ders => {

            if (
                sertifikalar.has(ders.sertifikaKodu) &&
                sertifikalar.get(ders.sertifikaKodu) !== ders.sertifikaAdi
            ) {
                throw new Error(
                    "Aynı sertifika kodunda farklı sertifika adları var."
                );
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

    sertifikaSelect.disabled = sertifikalar.size === 0;

    if (sertifikalar.size === 0) {

        sertifikaSelect.innerHTML =
            '<option value="">Bu bölüme ait sertifika bulunamadı.</option>';

    }

}



// ==========================================
// BÖLÜM SEÇİMİ
// ==========================================

const bolumSelect = document.getElementById("bolumSelect");

bolumSelect.addEventListener("change", function() {

    aktifBolum = this.value;

    // Önceki sertifika ve dersleri temizle
    aktifSertifika = "";

    secilenDersler = [];
    aramaSecimleri.clear();

    // Sertifika listesini yeni bölüme göre oluştur
    sertifikalariOlustur();

    // Ders arama alanını kapat
    dersAramaAlani.hidden = true;

    // Önceki arama sonuçlarını temizle
    dersKodu.value = "";
    aramaSonucu.innerHTML = "";

    // Eklenen dersleri sıfırla
    dersleriGoster();

    // Önceki dilekçe önizlemesini kapat
    dilekceOutput.hidden = true;

});



// ==========================================
// 6. SERTİFİKA SEÇİMİ
// ==========================================

sertifikaSelect.addEventListener("change", function() {

    aktifSertifika = this.value;

    secilenDersler = [];
    aramaSecimleri.clear();

    dersKodu.value = "";
    aramaSonucu.innerHTML = "";

    dersleriGoster();

const sertifikaDersleri = tumDersler.filter(ders =>
    ders.bolum === aktifBolum &&
    String(ders.sertifikaKodu).trim() === String(aktifSertifika).trim()
);

const esdegerVarMi = sertifikaDersleri.some(
    ders => ders.esdegerGrup
);

const bilgiKutusu = document.getElementById("esdegerBilgi");

if (bilgiKutusu) {
    bilgiKutusu.hidden = !esdegerVarMi;
}
    
    dilekceOutput.hidden = true;

    dersAramaAlani.hidden = !aktifSertifika;

    if (aktifSertifika) {
        dersKodu.focus();
    }

});



alanSecimi.addEventListener("change", function () {

    ekBilgi.value = "";

    if (this.value === "") {
        ekBilgiAlani.hidden = true;
        return;
    }

    ekBilgiAlani.hidden = false;

    if (this.value === "Bitirme Çalışması") {

        ekBilgiLabel.textContent =
            "Bitirme çalışması konusunu yazınız:";

    } else if (this.value === "İşletmede Mesleki Eğitim (KOOP)") {

        ekBilgiLabel.textContent =
            "KOOP yapılan şirket adını yazınız:";

    } else {

        ekBilgiLabel.textContent =
            "Staj yapılan şirket adını yazınız:";

    }

    // Seçim değişince önceki dilekçe önizlemesini kapat
    dilekceOutput.hidden = true;

});


// ==========================================
// 7. TOPLU DERS ARAMA VE SEÇİM
// ==========================================

function dersAra(arananKod) {

    aramaSonucu.innerHTML = "";
    aramaSecimleri.clear();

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
    ders.bolum === aktifBolum &&
    excelSertifika === String(aktifSertifika).trim() &&
    excelDersKodu.includes(aranan)
);

    });

    if (bulunanlar.length === 0) {
        aramaSonucu.textContent = "Eşleşen ders bulunamadı.";
        return;
    }

    // Başlık
    const baslik = document.createElement("p");
    baslik.textContent = bulunanlar.length + " ders bulundu. Eklemek istediklerinizi seçiniz.";
    baslik.style.fontWeight = "bold";

    aramaSonucu.appendChild(baslik);

    // Ders kartlarının bulunduğu alan
    const liste = document.createElement("div");

    bulunanlar.forEach(ders => {

        const kart = document.createElement("div");
        kart.className = "course-card";

        const solAlan = document.createElement("div");
        solAlan.style.display = "flex";
        solAlan.style.alignItems = "center";
        solAlan.style.gap = "12px";
        solAlan.style.flex = "1";
        solAlan.style.minWidth = "0";

        const checkbox = document.createElement("input");
        checkbox.type = "checkbox";
        checkbox.style.width = "20px";
        checkbox.style.height = "20px";
        checkbox.style.flexShrink = "0";

        const zatenEkli = secilenDersler.some(
            d => d.dersKodu === ders.dersKodu
        );

        checkbox.disabled = zatenEkli;

        const bilgi = document.createElement("div");
        bilgi.className = "course-info";

        const kod = document.createElement("div");
        kod.className = "course-code";
        kod.textContent = ders.dersKodu;

        const ad = document.createElement("div");
        ad.className = "course-name";
        ad.textContent = ders.dersAdi;

        bilgi.appendChild(kod);
        bilgi.appendChild(ad);

        solAlan.appendChild(checkbox);
        solAlan.appendChild(bilgi);

        if (zatenEkli) {
            const etiket = document.createElement("span");
            etiket.textContent = "Eklendi";
            etiket.style.color = "#217344";
            etiket.style.fontSize = "12px";
            kart.appendChild(solAlan);
            kart.appendChild(etiket);
        } else {
            kart.appendChild(solAlan);
        }

        checkbox.addEventListener("change", function() {

    if (this.checked) {

        aramaSecimleri.add(ders.dersKodu);

        // Eşdeğer dersleri pasifleştir
        if (ders.esdegerGrup) {

            liste.querySelectorAll('input[type="checkbox"]')
            .forEach((cb, index) => {

                const digerDers = bulunanlar[index];

                if (
                    digerDers.esdegerGrup === ders.esdegerGrup &&
                    digerDers.dersKodu !== ders.dersKodu
                ) {

                    cb.disabled = true;

                }

            });

        }

    } else {

        aramaSecimleri.delete(ders.dersKodu);

        // Seçim kaldırılırsa eşdeğerleri tekrar aç
        if (ders.esdegerGrup) {

            liste.querySelectorAll('input[type="checkbox"]')
            .forEach((cb, index) => {

                const digerDers = bulunanlar[index];

                if (
                    digerDers.esdegerGrup === ders.esdegerGrup &&
                    digerDers.dersKodu !== ders.dersKodu
                ) {

                    cb.disabled = false;

                }

            });

        }

    }

    secimSayisiniGuncelle();

});

        liste.appendChild(kart);

    });

    aramaSonucu.appendChild(liste);

    // Tümünü seç / temizle butonları
    const kontrolAlani = document.createElement("div");
    kontrolAlani.style.display = "flex";
    kontrolAlani.style.gap = "8px";
    kontrolAlani.style.flexWrap = "wrap";
    kontrolAlani.style.marginTop = "12px";

    const tumunuSec = document.createElement("button");
    tumunuSec.type = "button";
    tumunuSec.textContent = "Tümünü Seç";

    const secimiTemizle = document.createElement("button");
    secimiTemizle.type = "button";
    secimiTemizle.textContent = "Seçimi Temizle";

    kontrolAlani.appendChild(tumunuSec);
    kontrolAlani.appendChild(secimiTemizle);

    aramaSonucu.appendChild(kontrolAlani);

    // Seçim sayacı
    const sayac = document.createElement("p");
    sayac.style.marginTop = "12px";
    sayac.style.fontWeight = "bold";

    aramaSonucu.appendChild(sayac);

    // Toplu ekleme butonu
    const topluEkle = document.createElement("button");
    topluEkle.type = "button";
    topluEkle.className = "primary-btn";
    topluEkle.textContent = "Seçilen Dersleri Ekle";
    topluEkle.style.marginTop = "10px";
    topluEkle.disabled = true;

    aramaSonucu.appendChild(topluEkle);

    function secimSayisiniGuncelle() {

        const sayi = aramaSecimleri.size;

        sayac.textContent = sayi + " ders seçildi.";

        topluEkle.textContent =
            sayi + " Dersi Ekle";

        topluEkle.disabled = sayi === 0;

    }

    // Tüm uygun dersleri seç
    tumunuSec.addEventListener("click", function() {

    const checkboxlar = liste.querySelectorAll(
        'input[type="checkbox"]'
    );

    checkboxlar.forEach(cb => {

        if (!cb.disabled) {

            cb.checked = true;
            cb.dispatchEvent(new Event("change"));

        }

    });

});

    // Seçimleri temizle
    secimiTemizle.addEventListener("click", function() {

        const checkboxlar = liste.querySelectorAll(
            'input[type="checkbox"]'
        );

        checkboxlar.forEach(cb => {
            if (!cb.disabled) {
                cb.checked = false;
                cb.dispatchEvent(new Event("change"));
            }
        });

    });

    // Seçilen dersleri topluca ekle
    topluEkle.addEventListener("click", function() {

        const eklenecekler = bulunanlar.filter(ders =>
            aramaSecimleri.has(ders.dersKodu)
        );

        dersleriTopluEkle(eklenecekler);

    });

    secimSayisiniGuncelle();

}


// Ders kodu yazıldıkça arama yap
dersKodu.addEventListener("input", function() {
    dersAra(this.value);
});


// ==========================================
// 8. DERSLERİ TOPLU EKLE
// ==========================================

function dersleriTopluEkle(dersler) {

    const yeniDersler = dersler.filter(ders => {

    // Aynı ders zaten ekli mi?
    if (
        secilenDersler.some(
            mevcut => mevcut.dersKodu === ders.dersKodu
        )
    ) {
        return false;
    }


    // Eşdeğer grup kontrolü
    if (ders.esdegerGrup) {

        const ayniGrupVar = secilenDersler.some(
            mevcut =>
                mevcut.esdegerGrup &&
                mevcut.esdegerGrup === ders.esdegerGrup
        );

        if (ayniGrupVar) {
            return false;
        }

    }

    return true;

});

    if (secilenDersler.length + yeniDersler.length > MAX_DERS) {

        alert(
            "En fazla " + MAX_DERS +
            " ders ekleyebilirsiniz. Şu anda " +
            secilenDersler.length +
            " dersiniz var."
        );

        return;

    }

    if (yeniDersler.length === 0) return;

    yeniDersler.forEach(ders => {

        secilenDersler.push({
    dersKodu: ders.dersKodu,
    dersAdi: ders.dersAdi,
    esdegerGrup: ders.esdegerGrup
});

    });

    // Arama alanını temizle
    dersKodu.value = "";
    aramaSonucu.innerHTML = "";
    aramaSecimleri.clear();

    // Eklenen dersleri güncelle
    dersleriGoster();

    // Dilekçe önizlemesini gizle
    dilekceOutput.hidden = true;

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

    let donem;
    let akademikYil;

    if (ay >= 2 && ay <= 7) {
        donem = "BAHAR";
        akademikYil = `${yil - 1}-${yil}`;
    } else {
        donem = "GÜZ";

        if (ay >= 8) {
            akademikYil = `${yil}-${yil + 1}`;
        } else {
            akademikYil = `${yil - 1}-${yil}`;
        }
    }

    return { akademikYil, donem };

}


// ==========================================
// 11. TELEFON FORMATLAMA
// ==========================================

function formatTelefon(text) {

    let num = text.replace(/\D/g, "");

    // +90 veya 90 ülke kodunu kaldır
    if (num.startsWith("90") && num.length === 12) {
        num = num.substring(2);
    }

    // Başındaki sıfırı kaldır
    if (num.startsWith("0") && num.length === 11) {
        num = num.substring(1);
    }

    // 10 haneli numarayı biçimlendir
    if (num.length === 10) {

        return `(${num.substring(0, 3)}) ${num.substring(3, 6)} ${num.substring(6, 8)} ${num.substring(8, 10)}`;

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

const secilenAlan = alanSecimi.value;
const girilenEkBilgi = ekBilgi.value.trim();
    
if (!secilenAlan) {
    alert("Lütfen sertifikaya uygun alanı seçiniz.");
    return;
}

if (!girilenEkBilgi) {

    if (secilenAlan === "Bitirme Çalışması") {

        alert("Lütfen bitirme çalışması konusunu yazınız.");

    } else {

        alert("Lütfen staj yapılan şirket adını yazınız.");

    }

    return;
}

    
const adSoyad = document.getElementById("adSoyad").value
    .trim()
    .replace(/\s+/g, " ")
    .toLocaleUpperCase("tr-TR");
    
    const numara = document.getElementById("numara").value.trim();
    const telefon = document.getElementById("telefon").value.trim();
    const email = document.getElementById("emailUser").value.trim();
    
    const bolum = document.getElementById("bolumSelect").value;

    const sertifika = tumDersler.find(
    d =>
        d.bolum === aktifBolum &&
        d.sertifikaKodu === aktifSertifika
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
    adSoyad;

document.getElementById("outNo").textContent =
    "Öğrenci No: " + numara;

document.getElementById("outTelefon").textContent =
    "Cep Tel: " + formatTelefon(telefon);

    document.getElementById("outEmail").textContent =
        "E-posta: " + email;

    document.getElementById("outTarih").textContent =
        "Tarih: " + tarih.toLocaleDateString("tr-TR");

    // Dersleri 1), 2), 3) biçiminde yaz

    const dersAlani = document.getElementById("outDersler");

    dersAlani.innerHTML = "";

    secilenDersler.forEach((ders, index) => {

        const satir = document.createElement("p");

        satir.textContent =
            `${index + 1}) ${ders.dersKodu} - ${ders.dersAdi}`;

        dersAlani.appendChild(satir);

    });

    
const outEkBilgi = document.getElementById("outEkBilgi");

const outIkinciEk = document.getElementById("outIkinciEk");

// Alan seçimine göre ikinci ekin adını belirle
if (secilenAlan === "Bitirme Çalışması") {

    outIkinciEk.textContent = "2) Bitirme tez danışmanı tarafından tezin sertifika alanıyla ilişkili olduğu belirtilerek imzalanmış poster belgesi";

    outEkBilgi.innerHTML =
        "<p><strong>Uygulama Esasları 5.Madde 3.fıkra Uygun Alan:</strong> Bitirme Çalışması</p>" +
        "<p><strong>Tez Konusu:</strong> "
        + girilenEkBilgi +
        "</p>";

} else if (secilenAlan === "İşletmede Mesleki Eğitim (KOOP)") {

    outIkinciEk.textContent = "2) Eğitimin başarıyla tamamlandığını gösteren, iş yerinden/kurumdan alınmış ve bölüm başkanlığı tarafından ilgili sertifika alanıyla ilişkili olduğu belirtilerek imzalanmış belge";

    outEkBilgi.innerHTML =
        "<p><strong>Uygulama Esasları 5.Madde 3.fıkra Uygun Alan:</strong> "
        + secilenAlan +
        "</p>" +
        "<p><strong>KOOP Yapılan Şirket Adı:</strong> "
        + girilenEkBilgi +
        "</p>";

} else {

    outIkinciEk.textContent = "2) Stajın başarıyla tamamlandığını gösteren, iş yerinden/kurumdan alınmış ve bölüm başkanlığı tarafından ilgili sertifika alanıyla ilişkili olduğu belirtilerek imzalanmış belge";

    outEkBilgi.innerHTML =
        "<p><strong>Uygulama Esasları 5.Madde 3.fıkra Uygun Alan:</strong> "
        + secilenAlan +
        "</p>" +
        "<p><strong>Staj Yapılan Şirket Adı:</strong> "
        + girilenEkBilgi +
        "</p>";

}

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

    const adSoyad = document.getElementById("adSoyad").value
    .trim()
    .replace(/\s+/g, " ")
    .toLocaleUpperCase("tr-TR");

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
        kopya.style.colorScheme = "light";

        document.body.appendChild(kopya);

        // PDF için görsel oluştur
        const canvas = await html2canvas(kopya, {
    scale: 2,
    useCORS: true,
    backgroundColor: "#ffffff",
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

        pdf.save(`${adSoyad}_Sertifika_Dilekcesi.pdf`);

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
