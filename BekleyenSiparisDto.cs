using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace BekleyenSatışSiparişleriYönetim
{
    internal class BekleyenSiparisDto
    {
        public string CariHesapKodu { get; set; }
        public string CariHesapUnvani { get; set; }
        public int BekleyenSiparisSayisi { get; set; }
        public int BekleyenSiparisKalemiSayisi { get; set;}
        public decimal ToplamMiktar { get; set; }
        public decimal SevkEdilenMiktar { get; set; }
        public decimal KalanMiktar { get; set; }
        public decimal BekleyenTutarTL { get; set; }
        public decimal BekleyenTutarEUR{ get; set; }
        public int OrtalamaGecenGun { get; set; }

    }
}
