# RentACarOtomasyonu

C# Windows Forms ve Microsoft SQL Server (.NET 7) kullanılarak geliştirilmiş masaüstü araç kiralama otomasyonu.

## Öne Çıkan Modüller
- Kullanıcı yönetimi ve roller
- Araç yönetimi
- Müşteri yönetimi
- Kiralama işlemleri
- Ödeme yönetimi
- Ana ekran / Dashboard
- İstatistikler ve grafikler
- Yazdırma ve önizleme

## Kullanılan Teknolojiler
- **Dil ve Çatı:** C#, .NET 7, Windows Forms
- **Veritabanı:** Microsoft SQL Server (`RentACarDB`)
- **Veri Erişimi ve Görselleştirme:** SQL Client, DataVisualization

## Veritabanı Yapısı (`RentACarDB`)
Projede şu tablolar yer alır:
- `Kullanicilar`
- `Roller`
- `Arabalar`
- `Musteriler`
- `Kiralamalar`
- `Odemeler`

## Kurulum ve Çalıştırma
1. Bilgisayarınızda **Microsoft SQL Server** ve **SSMS** kurulu olduğundan emin olun.
2. `RentACarDB` veritabanını ve yukarıdaki 6 tabloyu oluşturun.
3. `AnaForm.cs` ve `Form1.cs` içindeki `ConnectionString` değerini kendi SQL Server örneğinize göre kontrol edin.
4. `RentACarOtomasyonu.csproj` dosyasını açıp projeyi derleyin ve çalıştırın.

## Geliştirici
**Samet Zengin** — Junior IT Specialist | IT Support | Linux | Docker | C# | SQL Server  
- GitHub: https://github.com/asametzengin  
- LinkedIn: https://www.linkedin.com/in/samet-zengin-b2b953283/
