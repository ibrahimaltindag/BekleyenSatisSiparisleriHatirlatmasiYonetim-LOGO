# Bekleyen Satış Siparişleri Yönetim Servisi

Bu proje, birden fazla Logo Tiger veritabanındaki bekleyen satış siparişlerini belirlenen kurallara göre sorgular. Sonuçları tek bir HTML e-posta ve firma bazlı çalışma sayfaları içeren Excel eki olarak yönetime gönderir.

Uygulama Windows Service olarak çalışır ve işlem sonuçlarını hem metin dosyasına hem de SQL log tablosuna yazar.

### .NET Framework sürümü

`.NET Framework 4.7.2`

## 1. SQL görünümünü hazırlama

`BekleyenSiparislerYonetimView.txt` içindeki sorgu, rapora dahil edilecek her Logo firması ve dönemi için uyarlanarak ilgili Logo veritabanında görünüm olarak oluşturulmalıdır.

Örnek görünüm adı:

```sql
dbo.VW_BEKLEYENSATISSIPARISLERIYONETIM_MAIL_001
```

Firma ve dönem numarasına göre değiştirilmesi gereken temel tablolar:

- `LG_001_01_ORFICHE`: Firma `001`, dönem `01`.
- `LG_001_01_ORFLINE`: Firma `001`, dönem `01`.
- `LG_001_CLCARD`: Firma `001`.
- `LV_001_01_GNTOTST`: Firma `001`, dönem `01`.

Örnek eşleştirme:

- Firma: `520`
- Dönem: `01`
- Görünüm: `dbo.VW_BEKLEYENSATISSIPARISLERIYONETIM_MAIL_520`
- Sipariş tabloları: `LG_520_01_ORFICHE`, `LG_520_01_ORFLINE`
- Cari hesap tablosu: `LG_520_CLCARD`
- Stok görünümü: `LV_520_01_GNTOTST`

### İş kuralları

Mevcut sorgu aşağıdaki kayıtları raporlar:

- Kapanmamış ve bekleyen miktarı bulunan satış siparişi satırları.
- Hizmet satırları, gün sınırı uygulanmadan.
- Stoğu olmayan ürün satırları, sipariş tarihi `30` günü geçtiğinde.
- Stoğu olan ürün satırları, sipariş tarihi `7` günü geçtiğinde.
- Bekleyen tutarlar indirim oranı dikkate alınarak TL ve EUR cinsinden hesaplanır.
- EUR karşılığı için `L_DAILYEXCHANGES` tablosundaki `CRTYPE = 20` olan son geçerli kur kullanılır.

İşletmenin kuralları farklıysa sorgudaki `30` ve `7` günlük eşikler değiştirilmelidir.

Uygulama aşağıdaki kolon adlarını doğrudan beklemektedir:

```text
CariHesapKodu
CariHesapUnvani
BekleyenSiparisSayisi
BekleyenSiparisKalemiSayisi
ToplamMiktar
SevkEdilenMiktar
KalanMiktar
BekleyenTutarTL
BekleyenTutarEUR
OrtalamaGecenGun
```

Görünümü oluşturduktan sonra örnek kontrol:

```sql
SELECT TOP (100) *
FROM dbo.VW_BEKLEYENSATISSIPARISLERIYONETIM_MAIL_001
ORDER BY BekleyenTutarTL DESC, CariHesapKodu;
```

## 2. SQL log veritabanını hazırlama

`YonetimServiceLog LOG TABLOSU VE İNDEXLER.sql` dosyası çalıştırılmadan önce `BekleyenSiparisler` adlı log veritabanı oluşturulmalıdır.

Gerekirse scriptteki aşağıdaki satırı gerçek log veritabanı adıyla değiştirin:

```sql
USE BekleyenSiparisler;
```

Script aşağıdakileri oluşturur:

- `dbo.YonetimServiceLog` tablosu
- Tarihe göre log indeksi
- Job adı ve tarihe göre log indeksi

`LogDb` bağlantısındaki SQL kullanıcısına `dbo.YonetimServiceLog` tablosu için en az `INSERT` yetkisi verilmelidir.

## 3. `App.config` ayarlarını düzenleme

`App.config` içindeki örnek sunucu, veritabanı, kullanıcı, parola ve e-posta değerlerini ortamınıza göre değiştirin.

### Aylık çalışma zamanı

| Anahtar | Açıklama |
|---|---|
| `RunDayOfMonth` | Servisin çalışacağı ayın günü. |
| `RunHour` | Çalışma saati, 24 saat formatında. |
| `RunMinute` | Çalışma dakikası. |
| `TimerIntervalMinutes` | Çalışma zamanının kaç dakikada bir kontrol edileceği. |

Örnek:

```xml
<add key="RunDayOfMonth" value="1" />
<add key="RunHour" value="09" />
<add key="RunMinute" value="00" />
<add key="TimerIntervalMinutes" value="5" />
```

Bu ayarlar servisin her ayın `1`inci günü saat `09:00` sonrasındaki ilk timer kontrolünde çalışmasını sağlar.

Önemli kurallar:

- Servis açılır açılmaz rapor oluşturmaz.
- Servis yalnızca `RunDayOfMonth` ile belirtilen gün çalışır.
- Belirtilen gün servis kapalı kalırsa sonraki gün çalışmaz.
- Aynı ay içinde tekrar çalışması servis belleğinde engellenir.
- Başarılı çalışmadan sonra servis yeniden başlatılırsa aynı gün tekrar e-posta gönderebilir.

### SMTP ayarları

| Anahtar | Açıklama |
|---|---|
| `SmtpHost` | SMTP sunucu adresi. |
| `SmtpPort` | SMTP portu. Office 365 için genellikle `587`. |
| `SmtpUser` | SMTP kullanıcı adı. |
| `SmtpPassword` | SMTP parolası veya uygulama parolası. |
| `EnableSsl` | SMTP sunucusuna göre `true` veya `false`. |

```xml
<add key="SmtpHost" value="smtp.office365.com" />
<add key="SmtpPort" value="587" />
<add key="SmtpUser" value="noreply@example.com" />
<add key="SmtpPassword" value="SMTP_PASSWORD" />
<add key="EnableSsl" value="true" />
```

### Yönetim e-postası

Tüm firmaların sonuçları tek e-posta içinde gönderilir.

| Anahtar | Açıklama |
|---|---|
| `ManagementMailFrom` | Gönderici adresi. |
| `ManagementMailTo` | Ana alıcı adresleri. |
| `ManagementMailBcc` | Gizli alıcı adresleri. Boş bırakılabilir. |
| `ManagementMailSubject` | E-posta konusu. `{Tarih}` gönderim tarihinde değiştirilir. |

```xml
<add key="ManagementMailFrom" value="noreply@example.com" />
<add key="ManagementMailTo" value="yonetim@example.com" />
<add key="ManagementMailBcc" value="audit@example.com" />
<add key="ManagementMailSubject" value="Bekleyen Satış Siparişleri Yönetim Raporu - {Tarih}" />
```

Birden fazla alıcı noktalı virgül (`;`) ile ayrılabilir.

`ManagementMailFrom` adresinin SMTP hesabı tarafından gönderime yetkili olması gerekir.

### Firma job tanımları

`JobNames`, rapora dahil edilecek firmaları ve çalışma sırasını virgülle ayırır:

```xml
<add key="JobNames" value="001,002,003" />
```

Her job için aşağıdaki ayarlar bulunmalıdır:

```text
<JobAdi>.DisplayName
<JobAdi>.ConnectionStringName
<JobAdi>.ViewName
```

Örnek:

```xml
<add key="001.DisplayName" value="Firma 001" />
<add key="001.ConnectionStringName" value="LogoDb001" />
<add key="001.ViewName" value="dbo.VW_BEKLEYENSATISSIPARISLERIYONETIM_MAIL_001" />
```

Önemli kurallar:

- Job adı, `JobNames` ve ilgili ayar anahtarlarında birebir aynı yazılmalıdır.
- `DisplayName`, e-posta bölüm başlığında ve Excel sayfa adında kullanılır.
- `ConnectionStringName`, `connectionStrings` bölümündeki bir adla eşleşmelidir.
- `ViewName`, ilgili Logo veritabanındaki tam görünüm adı olmalıdır.
- Görünüm adında yalnızca harf, rakam, alt çizgi ve nokta kullanılabilir.
- Bir firmayı geçici olarak kapatmak için adını `JobNames` listesinden çıkarın.
- Firma `DisplayName` değerlerinin benzersiz olması önerilir.

### Veritabanı bağlantıları

Her Logo veritabanı için ayrı bağlantı tanımlayın:

```xml
<add name="LogoDb001"
     connectionString="Server=SQL_SERVER;Database=LOGO_DATABASE;User Id=SQL_USER;Password=SQL_PASSWORD;TrustServerCertificate=True;"
     providerName="System.Data.SqlClient" />
```

Log bağlantısının adı kod tarafından sabit olarak `LogDb` beklenir:

```xml
<add name="LogDb"
     connectionString="Server=LOG_SERVER;Database=BekleyenSiparisler;User Id=LOG_USER;Password=LOG_PASSWORD;TrustServerCertificate=True;"
     providerName="System.Data.SqlClient" />
```

`LogDb` adı değiştirilirse kaynak kodda da değişiklik yapılmalıdır.

## 4. Yetkiler

Servisin kullandığı hesap ve SQL kullanıcıları için aşağıdakileri doğrulayın:

- Logo görünümlerine `SELECT` yetkisi.
- `dbo.YonetimServiceLog` tablosuna `INSERT` yetkisi.
- SQL Server ve SMTP sunucularına ağ erişimi.
- SMTP hesabının gönderim yetkisi.
- Windows servis hesabının uygulama klasörüne yazma yetkisi.
- Windows servis hesabının geçici klasöre yazma ve silme yetkisi.

Uygulama metin logunu çalıştığı klasöre aşağıdaki adla yazar:

```text
yonetim-service-log.txt
```

Servis `Program Files` altında veya kısıtlı bir hesapla çalışıyorsa uygulama klasörüne `Modify` yetkisi verilmelidir.

## 5. NuGet paketlerini geri yükleme ve derleme

Çözümü Visual Studio ile açın:

```text
BekleyenSatışSiparişleriYönetim.sln
```

Ardından:

1. NuGet paketlerini geri yükleyin.
2. Hedef framework sürümünü doğrulayın.
3. `Release` modunda derleyin.
4. `bin\Release` klasöründeki tüm dosyaları servis klasörüne kopyalayın.

Excel oluşturmak için `ClosedXML` kullanılır. Bu nedenle bağımlı DLL dosyaları da dağıtım klasöründe bulunmalıdır.

Dağıtım klasöründe en azından:

- `BekleyenSatışSiparişleriYönetim.exe`
- `BekleyenSatışSiparişleriYönetim.exe.config`
- Bağımlı DLL dosyaları

bulunmalıdır.

Sunucuda düzenlenecek dosya, kaynak projedeki `App.config` değil, derleme çıktısındaki `.exe.config` dosyasıdır.

## 6. Windows Service kurulumu

Komut İstemi veya PowerShell'i yönetici olarak açın.

Kod içinde tanımlı servis adı:

```text
BekleyenSatisSiparisleriYonetimService
```

Servisi oluşturun:

```bat
sc.exe create BekleyenSatisSiparisleriYonetimService binPath= "C:\Services\BekleyenSatisSiparisleriYonetim\BekleyenSatışSiparişleriYönetim.exe" start= auto DisplayName= "Bekleyen Satış Siparişleri Yönetim Servisi"
```

Servisi başlatın:

```bat
sc.exe start BekleyenSatisSiparisleriYonetimService
```

Servisi kaldırın:

```bat
sc.exe stop BekleyenSatisSiparisleriYonetimService
sc.exe delete BekleyenSatisSiparisleriYonetimService
```

Servis farklı bir Windows hesabıyla çalışacaksa `services.msc` üzerinden hesap tanımlanmalı ve ilgili hesaba “Hizmet olarak oturum aç” hakkı verilmelidir.

## 7. Kurulum sonrası kontrol

Aşağıdaki kontrolleri sırasıyla yapın:

1. Windows Services ekranında servisin `Running` olduğunu doğrulayın.
2. `yonetim-service-log.txt` dosyasının oluştuğunu kontrol edin.
3. Timer tetiklenme kayıtlarını inceleyin.
4. Her firmanın SQL görünümünü manuel çalıştırın.
5. `dbo.YonetimServiceLog` tablosundaki kayıtları kontrol edin.
6. E-postanın HTML içerikle geldiğini doğrulayın.
7. Excel ekinde her firma için ayrı sayfa bulunduğunu kontrol edin.

SQL log kontrol sorgusu:

```sql
SELECT TOP (100)
    LogDate,
    JobName,
    Status,
    Success,
    Detail,
    MachineName,
    ServiceName
FROM dbo.YonetimServiceLog
ORDER BY LogDate DESC;
```

## Çalışma davranışı

- Tüm firmaların verileri sırayla okunur.
- Firmalar tek HTML e-posta içinde ayrı bölümler halinde gösterilir.
- Tek Excel dosyası oluşturulur.
- Her firma için ayrı Excel sayfası oluşturulur.
- Kayıtlar `BekleyenTutarTL` alanına göre büyükten küçüğe sıralanır.
- Firma verisi boşsa e-postada kayıt bulunamadığı belirtilir.
- Geçici Excel dosyası gönderimden sonra silinir.
- Başarılı işlem `YONETIM_MAIL / COMPLETED` olarak loglanır.
- Hata oluşursa `YONETIM_MAIL / ERROR` olarak loglanır.
- SQL sorgularının zaman aşımı süresi `300` saniyedir.

## Sık karşılaşılan sorunlar

### Servis çalışıyor fakat rapor oluşmuyor

- `RunDayOfMonth`, `RunHour` ve `RunMinute` değerlerini kontrol edin.
- Servisin doğru ay gününde çalıştığını doğrulayın.
- `TimerIntervalMinutes` süresinin dolmasını bekleyin.
- `yonetim-service-log.txt` kayıtlarını inceleyin.

### E-posta gönderilemiyor

- SMTP sunucu, port, kullanıcı ve parola bilgilerini kontrol edin.
- `EnableSsl` değerini doğrulayın.
- Gönderici adresinin SMTP hesabı tarafından yetkili olduğunu kontrol edin.
- Alıcı adreslerini noktalı virgülle ayırın.

### Connection string bulunamadı

`<JobAdi>.ConnectionStringName` değeri ile `connectionStrings` bölümündeki `name` değeri aynı değildir veya bağlantı tanımı eksiktir.

### Görünüm bulunamadı

- `ViewName` yanlış olabilir.
- Firma veya dönem numarası yanlış uyarlanmış olabilir.
- Connection string yanlış veritabanını açıyor olabilir.
- Görünüm oluşturulmamış veya SQL kullanıcısına `SELECT` yetkisi verilmemiş olabilir.

### `yonetim-service-log.txt` oluşmuyor

Servis hesabının uygulama klasörüne yazma yetkisini kontrol edin.

### SQL log kaydı oluşmuyor

- `LogDb` bağlantısını kontrol edin.
- `dbo.YonetimServiceLog` tablosunun oluşturulduğunu doğrulayın.
- Log kullanıcısının `INSERT` yetkisini kontrol edin.

### Excel oluşturma hatası

- ClosedXML ve bağımlı DLL dosyalarını kontrol edin.
- Servis hesabının geçici klasöre yazabildiğini doğrulayın.
- Firma `DisplayName` değerlerinin benzersiz olduğunu kontrol edin.
- Sunucuda `.NET Framework 4.7.2` bulunduğunu doğrulayın.
