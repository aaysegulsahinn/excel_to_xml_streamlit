import streamlit as st
import pandas as pd
import xml.etree.ElementTree as ET
from xml.dom import minidom

st.set_page_config(page_title="Excel'den XML Oluşturucu", page_icon="📄")
st.title("📄 Excel'den XML Oluşturucu")
st.markdown("Bu uygulama ile resmi ÜRETİM BİLDİRİM FORMU formatına uygun XML çıktısı oluşturabilirsiniz.")

# 🖊️ Genel Bilgiler
st.subheader("🖊️ Genel Bilgiler")
col1, col2 = st.columns(2)
with col1:
    serbest_bolge = st.text_input("Serbest Bölge Adı", placeholder="Örn: Avrupa Serbest Bölgesi")
    ruhsat_no = st.text_input("Faaliyet Ruhsatı No", placeholder="Örn: 389")
with col2:
    ruhsat_konusu = st.text_input("Faaliyet Konusu", placeholder="Örn: ÜRETİM")
    giris_tarihi = st.text_input("Giriş Tarihi (YYYYMMDD)", placeholder="Örn: 20250701")

st.subheader("📂 Excel Yükle")
uploaded_file = st.file_uploader("Excel dosyasını seçin (.xlsx)", type=["xlsx"])

if uploaded_file:
    try:
        df = pd.read_excel(uploaded_file)
        if df.empty or df.columns.empty:
            st.error("❌ Yüklenen Excel geçerli değil veya sütun başlıkları eksik.")
        else:
            st.success("✅ Excel başarıyla yüklendi!")
            st.dataframe(df)

            if st.button("📤 XML OLUŞTUR"):
                if not ruhsat_no or not ruhsat_konusu or not serbest_bolge or not giris_tarihi:
                    st.error("Lütfen tüm genel bilgileri doldurunuz.")
                else:
                    root = ET.Element("UBFBilgileri", {"xmlns:xsi": "http://www.w3.org/2001/XMLSchema-instance"})

                    genel = ET.SubElement(root, "UBFGenelBilgiler")
                    ET.SubElement(genel, "SerbestBolgeAdi").text = serbest_bolge
                    ET.SubElement(genel, "FirmaFaaliyetRuhsatiNo").text = ruhsat_no
                    ET.SubElement(genel, "FirmaFaaliyetRuhsatiKonusu").text = ruhsat_konusu
                    ET.SubElement(genel, "GirisTarihi").text = giris_tarihi

                    urun_bilgi = ET.SubElement(root, "UrunBilgileri")

                    # Sabit Ürün bilgisi
                    urun = ET.SubElement(urun_bilgi, "Urun")
                    ET.SubElement(urun, "gtip").text = "870460000000"
                    ET.SubElement(urun, "UrunAdi").text = "ELEKTRİKLİ ARAÇ"
                    ET.SubElement(urun, "BirinciMiktar").text = "2"
                    ET.SubElement(urun, "BirinciBirim").text = "Adet"
                    ET.SubElement(urun, "UrunMensei").text = "Türkiye"

                    # Excel'den gelen HamMadde verileri
                    for _, row in df.iterrows():
                        hammade = ET.SubElement(urun_bilgi, "HamMadde")

                        def get_value(col):
                            val = row.get(col, "")
                            return "" if pd.isna(val) else str(val)

                        ET.SubElement(hammade, "ReferansFormTipi").text = get_value("ReferansFormTipi")
                        ET.SubElement(hammade, "ReferansFormNo").text = get_value("ReferansFormNo")
                        ET.SubElement(hammade, "ReferansFormYil").text = get_value("ReferansFormYil")
                        ET.SubElement(hammade, "ReferansSiraNo").text = get_value("ReferansSiraNo")
                        ET.SubElement(hammade, "gtip").text = get_value("GTIP")
                        ET.SubElement(hammade, "Cins").text = get_value("Açıklama")
                        ET.SubElement(hammade, "Mensei").text = get_value("Menşei")
                        ET.SubElement(hammade, "BirinciMiktar").text = get_value("Miktar")
                        ET.SubElement(hammade, "BirinciBirim").text = get_value("Miktar Br.")
                        ET.SubElement(hammade, "BirinciFireMiktar").text = get_value("Fire1")
                        ET.SubElement(hammade, "IkinciFireMiktar").text = get_value("Fire2")

                    # XML düzenle
                    rough_string = ET.tostring(root, encoding="utf-8")
                    reparsed = minidom.parseString(rough_string)
                    pretty_xml = reparsed.toprettyxml(indent="  ", encoding="utf-8")

                    st.success("✅ XML başarıyla oluşturuldu!")
                    st.download_button(
                        label="📥 XML dosyasını indir",
                        data=pretty_xml,
                        file_name="uretim_bildirim_formu.xml",
                        mime="application/xml"
                    )
    except Exception as e:
        st.error(f"❌ Excel okuma hatası: {e}")