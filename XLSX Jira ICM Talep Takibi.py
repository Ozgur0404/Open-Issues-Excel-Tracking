from selenium import webdriver
import time
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from datetime import datetime
from datetime import date
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.utils import formataddr
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


# excelden treeid okuyup sözlüğe yazma
wb = load_workbook("C:/Users/Özgür/Desktop/Jira Daily/ICM/Jira.xlsx")
ws = wb.active




row = 2
column = 1
treeIDlist = {}

Team1 = ["SERHAT SÖĞÜT", "olcay.abag", "MEHMET SAĞDIÇ", "Filiz YAZMACI"]
Team2 = ["cansu.nergis"]
Team3 = ["NİLSU GENÇ", "Mehmet Sahin"]
Team4 = ["MURAT AKTAŞ"]

while True:
    ticketNumber = ws.cell(row, column).value
    print(f"{row}.Ticket Number: {ticketNumber}")

    reporter = ws.cell(row, 5).value
    print(f"Reporter: {reporter}")

    updatedDate = ws.cell(row, 7).value
    print(f"UpdatedDate: {updatedDate}")

    status = ws.cell(row, 2).value
    print(f"Status: {status}")


    # *************************************zaman farkı hesaplama alanı************************************************
    # zaman farkı hesaplama alanı

    # çalışan

    tarih_str = str(updatedDate)

    tarih_obj = datetime.strptime(tarih_str, "%Y-%m-%d %H:%M:%S.%f")

    formatli_tarih = tarih_obj.strftime("%d.%m.%Y")

    print("okunan tarih:", formatli_tarih)



    # bugün
    bugun = date.today()
    formatli_bugun = bugun.strftime("%d.%m.%Y")

    print("Bugünün tarihi:", formatli_bugun)

    t1 = datetime.strptime(formatli_tarih, "%d.%m.%Y")
    t2 = datetime.strptime(formatli_bugun, "%d.%m.%Y")

    fark = t2 - t1

    print("Gün farkı:", fark.days)

    # *************************************zaman farkı hesaplama alanı************************************************

    if fark.days > int(2):

        # ********************************************************Kişi Kontrolü************************************************

        Team1 = ["SERHAT SÖĞÜT", "olcay.abag", "MEHMET SAĞDIÇ", "Filiz YAZMACI"]
        Team2 = ["cansu.nergis"]
        Team3 = ["NİLSU GENÇ", "Mehmet Sahin"]
        Team4 = ["MURAT AKTAŞ"]

        kisiler = []

        kisiler = [
            {"isim": "OZGUR DOGANOGLU", "email": "ozgur.doganoglu@ironmountain.com"},
            {"isim": "Abdullah ŞAHİN", "email": "abdullah.sahin@ironmountain.com"},
            {"isim": "Emre Karagülle", "email": "emre.karagulle@ironmountain.com"},
            {"isim": "Emre Ozkan", "email": "emre.ozkan@ironmountain.com"},
            {"isim": "Filiz YAZMACI", "email": "filiz.yazmaci@ironmountain.com"},
            {"isim": "cansu.nergis", "email": "cansu.nergis@ironmountain.com"},
            {"isim": "MEHMET SAĞDIÇ", "email": "mehmet.sagdic@ironmountain.com"},
            {"isim": "Mehmet Sahin", "email": "mehmet.sahin@ironmountain.com"},
            {"isim": "MURAT AKTAŞ", "email": "murat.aktas@ironmountain.com"},
            {"isim": "NİLSU GENÇ", "email": "nilsu.genc@ironmountain.com"},
            {"isim": "olcay.abag", "email": "olcay.abag@ironmountain.com"},
            {"isim": "SERHAT SÖĞÜT", "email": "serhat.sogut@ironmountain.com"}
        ]

        aranan_isim = reporter

        for kisi in kisiler:
            if kisi["isim"] == aranan_isim:
                print("Evet, kayıt bulundu:", kisi)
                mail = kisi["email"]
                print(mail)
                # ********************************************************Mail Gönderimi************************************************

                # Gönderici ve alıcı bilgileri
                # Friendly name'li gönderen bilgisi
                gonderici_ad = "Jira Bilgilendirme"  # Buraya istediğin adı yaz
                gonderici_mail = "testmail061996@gmail.com"

                if reporter in Team1:
                    cc = "abdullah.sahin@ironmountain.com"
                elif reporter in Team2:
                    cc = "emre.karagulle@ironmountain.com"
                elif reporter in Team3:
                    cc = "emre.ozkan@ironmountain.com"
                elif reporter in Team4:
                    cc= "ozgur.doganoglu@ironmountain.com"
                else:
                    cc = "abdullah.sahin@ironmountain.com"

                # kişi koşullandırması

                # cc = "abdullah.sahin@ironmountain.com"  # veya birden fazla: "cc1@example.com, cc2@example.com"
                alici = mail
                sifre = "************"  # Gmail için uygulama şifresi kullanman gerekebilir

                # E-posta içeriği
                konu = "Jira Üzerinde Ready For QA/Open Talep Takibi"
                # icerik = f"Merhabalar {reporter}, Bu eposta ICM talebiniz geciktirdiğiniz için gelmiştir. Statusu {status} olan {ticketNumber} numaralı talebiniz üzerinde {fark.days} günden fazladır aksiyon alınmadı. Lütfen gerekli işlemleri yapınız. "

                # HTML içeriği

                msg = MIMEMultipart("alternative")
                msg["Subject"] = konu
                msg["From"] = formataddr((gonderici_ad, gonderici_mail))
                msg["To"] = alici


                html = f"""
                <html>
                  <body>
                    <p>Merhabalar {reporter},<br><br>
                       Bu eposta ICM talebiniz geciktirdiğiniz için gelmiştir. Statusu {status} olan {ticketNumber} numaralı talebiniz üzerinde {fark.days} günden fazladır aksiyon alınmadı. Lütfen gerekli işlemleri yapınız.:<br>
                       <a href="https://irm-rmaas.atlassian.net/browse/{ticketNumber}">Talebi Görüntüle</a>
                    </p>
                  </body>
                </html>
                """


                # MIME yapısı
                msg = MIMEMultipart()
                msg["From"] = formataddr((gonderici_ad, gonderici_mail))
                msg["Cc"] = cc
                msg["To"] = alici
                msg["Subject"] = konu
                # msg.attach(MIMEText(html, "plain"))
                # MIMEText ile HTML olarak ekle
                msg.attach(MIMEText(html, "html"))

                # Alıcı listesini oluştur
                to_addrs = [alici] + [addr.strip() for addr in cc.split(",")]

                # SMTP ayarları
                try:
                    server = smtplib.SMTP("smtp.gmail.com", 587)
                    server.starttls()
                    server.login(gonderici_mail, sifre)
                    server.sendmail(gonderici_mail, to_addrs, msg.as_string())
                    server.quit()
                    print("E-posta başarıyla gönderildi.")
                    time.sleep(3)

                except:
                    try:
                        time.sleep(2)
                        server = smtplib.SMTP("smtp.gmail.com", 587)
                        server.starttls()
                        server.login(gonderici_mail, sifre)
                        server.sendmail(gonderici_mail, to_addrs, msg.as_string())
                        server.quit()
                        print("E-posta başarıyla gönderildi.")
                        time.sleep(3)

                    except Exception as e:
                        print("Hata oluştu:", e)

                # ********************************************************Mail Gönderimi************************************************

    row += 1

    if row == 500:
        break






















