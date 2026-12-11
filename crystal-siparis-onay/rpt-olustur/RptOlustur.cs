// Order Confirmation .rpt olusturucu
// ------------------------------------------------------------------
// SAP Crystal Reports RAS (.NET) SDK'si ile "ORDER CONFIRMATION" raporunu
// sifirdan kurar ve OrderConfirmation.rpt olarak kaydeder.
//
// Crystal derlemelerine (CrystalDecisions.*) derleme aninda baglanmaz;
// calisma aninda GAC'tan yukler ve 'dynamic' ile kullanir. Boylece kurulu
// Crystal surumu ne olursa olsun derlenir; bir adim o surumde
// desteklenmiyorsa atlanir ve sonda "ELLE YAPIN" listesinde bildirilir.
//
// Kullanim:  RptOlustur.exe <veri.xml> [bos.rpt]
//   veri.xml : LIOX'tan alinan ornek veri (ithalat...xml)
//   bos.rpt  : (istege bagli) Crystal'da File > New > Blank Report ile
//              kaydedilmis bos rapor. SDK'niz sifirdan yeni rapor
//              olusturmayi desteklemiyorsa bu dosya kullanilir.
// C# 5 ile uyumludur (Windows'taki .NET Framework csc.exe ile derlenir).

using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Reflection;

static class RptOlustur
{
    const double MM = 56.7;               // 1 mm = 56.7 twip
    static int T(double mm) { return (int)Math.Round(mm * MM); }

    static readonly List<string> Uyarilar = new List<string>();
    static readonly Dictionary<string, Type> TipOnbellek = new Dictionary<string, Type>();
    static readonly List<Assembly> CrDerlemeler = new List<Assembly>();

    static dynamic rcd;                   // ReportClientDocument
    static dynamic rd;                    // ReportDocument (bos.rpt yolu kullanilirsa)
    static string TB = "REPORT_TABLE_NEW"; // tablo takma adi (formul icinde)
    static string GorselKlasor;

    // Sutun yerlesimi (mm) – sag panel 151 mm'deki dikey cizginin sagi
    static readonly double[] SutunX = { 0, 21, 97, 111, 128 };
    static readonly double[] SutunW = { 21, 76, 14, 17, 20 };
    const double CizgiX = 151, PanelX = 153, PanelW = 24, GenislikMM = 177;

    static int Main(string[] args)
    {
        // .bat bos parametreleri "" olarak gonderebilir; sira korunur, bos = verilmemis
        Func<int, string> P = n => n < args.Length && (args[n] ?? "").Trim().Trim('"').Length > 0 ? args[n].Trim().Trim('"') : null;
        if (P(0) == null)
        {
            Console.WriteLine("Kullanim: RptOlustur.exe <veri.xml> [bos.rpt] [crystal-dll-klasoru]");
            return 2;
        }
        string xml = Path.GetFullPath(P(0));
        string bos = P(1) != null ? Path.GetFullPath(P(1)) : null;
        if (P(2) != null) Environment.SetEnvironmentVariable("CRYSTAL_DLL_KLASOR", Path.GetFullPath(P(2)));
        if (!File.Exists(xml))
        {
            Console.WriteLine("Veri dosyasi bulunamadi: " + xml);
            return 2;
        }
        string klasor = AppDomain.CurrentDomain.BaseDirectory;
        GorselKlasor = Path.Combine(klasor, "img");
        if (!Directory.Exists(GorselKlasor)) GorselKlasor = Path.Combine(Path.GetDirectoryName(klasor.TrimEnd('\\', '/')), "img");

        try
        {
            Console.WriteLine("Islem: " + (Environment.Is64BitProcess ? "64 bit" : "32 bit"));
            DerlemeleriYukle();
            BelgeAc(bos ?? Path.Combine(klasor, "bos.rpt"));
            VeriKaynagiEkle(xml, klasor);
            GrupVeSiralama();
            Formuller();
            SayfaAyari();
            Yerlesim();
            Kaydet(klasor);
        }
        catch (Exception ex)
        {
            Exception ic = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
            Console.WriteLine();
            Console.WriteLine("HATA: " + ic.GetType().Name + ": " + ic.Message);
            Console.WriteLine(ic.StackTrace);
            UyarilariYaz(klasor);
            return 1;
        }
        UyarilariYaz(klasor);
        return 0;
    }

    // ------------------------------------------------------------ altyapi

    static readonly string[] CrAdlar = {
        "CrystalDecisions.Shared",
        "CrystalDecisions.CrystalReports.Engine",
        "CrystalDecisions.ReportAppServer.ClientDoc",
        "CrystalDecisions.ReportAppServer.Controllers",
        "CrystalDecisions.ReportAppServer.DataDefModel",
        "CrystalDecisions.ReportAppServer.ReportDefModel",
        "CrystalDecisions.ReportAppServer.CommonObjectModel",
        "CrystalDecisions.ReportAppServer.CommonControls",
        "CrystalDecisions.ReportAppServer.DataSetConversion",
        "CrystalDecisions.ReportAppServer.XmlSerialize",
        "CrystalDecisions.ReportAppServer.CubeDefModel",
        "CrystalDecisions.ReportAppServer.Prompting",
        "CrystalDecisions.ReportAppServer.ObjectFactory",
    };

    // dll adi (kucuk harf) -> diskte bulunan en uygun dosya
    static readonly Dictionary<string, string> DiskDll = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

    static void DerlemeleriYukle()
    {
        DiskteAra();
        AppDomain.CurrentDomain.AssemblyResolve += (s, e) =>
        {
            string ad = new AssemblyName(e.Name).Name;
            string yol;
            if (DiskDll.TryGetValue(ad, out yol)) { try { return Assembly.LoadFrom(yol); } catch { } }
            return null;
        };

        foreach (string ad in CrAdlar)
        {
            Assembly a = null;
#pragma warning disable 618
            try { a = Assembly.LoadWithPartialName(ad); } catch { }
#pragma warning restore 618
            string yol;
            if (a == null && DiskDll.TryGetValue(ad, out yol))
            {
                try { a = Assembly.LoadFrom(yol); }
                catch (Exception ex) { Console.WriteLine("  yuklenemedi: " + yol + " (" + ex.Message + ")"); }
            }
            if (a != null) { CrDerlemeler.Add(a); Console.WriteLine("  yuklendi: " + a.GetName().Name + " " + a.GetName().Version + "  [" + a.Location + "]"); }
            else Console.WriteLine("  bulunamadi: " + ad);
        }
        if (CrDerlemeler.Count < 4)
            throw new Exception(
                "Crystal Reports .NET kutuphaneleri bu bilgisayarda bulunamadi.\n" +
                "  Cozum: SAP'nin ucretsiz 'SAP Crystal Reports runtime engine for .NET Framework' (64 bit)\n" +
                "  paketini kurun (dosya adi CRRuntime_64bit_13_0_xx.msi), sonra OLUSTUR.bat'i tekrar calistirin.\n" +
                "  Ya da CrystalDecisions.*.dll dosyalarinin oldugu klasoru 3. parametre olarak verin:\n" +
                "     OLUSTUR.bat \"\" \"\" \"C:\\...\\dotnet\"");
    }

    static void DiskteAra()
    {
        var kokler = new List<string>();
        string ek = Environment.GetEnvironmentVariable("CRYSTAL_DLL_KLASOR");
        if (!string.IsNullOrEmpty(ek)) kokler.Add(ek);
        string win = Environment.GetEnvironmentVariable("WINDIR") ?? @"C:\Windows";
        kokler.Add(Path.Combine(win, @"Microsoft.NET\assembly"));
        kokler.Add(Path.Combine(win, "assembly"));
        foreach (string pf in new[] { Environment.GetEnvironmentVariable("ProgramFiles"),
                                      Environment.GetEnvironmentVariable("ProgramFiles(x86)"),
                                      Environment.GetEnvironmentVariable("ProgramW6432") })
        {
            if (string.IsNullOrEmpty(pf)) continue;
            kokler.Add(Path.Combine(pf, "SAP BusinessObjects"));
            kokler.Add(Path.Combine(pf, "Business Objects"));
            kokler.Add(Path.Combine(pf, "SAP"));
        }
        Console.WriteLine("Crystal kutuphaneleri araniyor...");
        string istenen = Environment.Is64BitProcess ? "x64" : "x86";
        string istenmeyen = Environment.Is64BitProcess ? "x86" : "x64";
        var adaylar = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        foreach (string kok in kokler.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (!Directory.Exists(kok)) continue;
            foreach (string dosya in GuvenliTara(kok, 9))
            {
                string ad = Path.GetFileNameWithoutExtension(dosya);
                if (!CrAdlar.Contains(ad, StringComparer.OrdinalIgnoreCase)) continue;
                List<string> l;
                if (!adaylar.TryGetValue(ad, out l)) adaylar[ad] = l = new List<string>();
                l.Add(dosya);
            }
        }
        foreach (var kv in adaylar)
        {
            // Bu islemin bit'ine uyan klasoru, sonra en yuksek surumu sec
            string sec = kv.Value
                .OrderByDescending(y => y.IndexOf(istenen, StringComparison.OrdinalIgnoreCase) >= 0 ? 1 : 0)
                .ThenBy(y => y.IndexOf(istenmeyen, StringComparison.OrdinalIgnoreCase) >= 0 ? 1 : 0)
                .ThenByDescending(y => { try { return new Version(System.Diagnostics.FileVersionInfo.GetVersionInfo(y).FileVersion.Split(' ')[0]); } catch { return new Version(0, 0); } })
                .First();
            DiskDll[kv.Key] = sec;
        }
        Console.WriteLine("  diskte bulunan Crystal dll: " + DiskDll.Count);
    }

    static IEnumerable<string> GuvenliTara(string kok, int derinlik)
    {
        var yigin = new Stack<KeyValuePair<string, int>>();
        yigin.Push(new KeyValuePair<string, int>(kok, 0));
        while (yigin.Count > 0)
        {
            var d = yigin.Pop();
            string[] dosyalar = new string[0], klasorler = new string[0];
            try { dosyalar = Directory.GetFiles(d.Key, "CrystalDecisions.*.dll"); } catch { }
            try { if (d.Value < derinlik) klasorler = Directory.GetDirectories(d.Key); } catch { }
            foreach (string f in dosyalar) yield return f;
            foreach (string k in klasorler) yigin.Push(new KeyValuePair<string, int>(k, d.Value + 1));
        }
    }

    static Type Tip(string ad)
    {
        Type t;
        if (TipOnbellek.TryGetValue(ad, out t)) return t;
        t = null;
        foreach (Assembly a in CrDerlemeler)
        {
            Type[] tipler;
            try { tipler = a.GetTypes(); } catch (ReflectionTypeLoadException e) { tipler = e.Types.Where(x => x != null).ToArray(); }
            foreach (Type x in tipler)
                if (x.Name == ad && (t == null || (x.Namespace ?? "").Contains("ReportAppServer"))) t = x;
        }
        TipOnbellek[ad] = t;
        return t;
    }

    static dynamic Yeni(string ad)
    {
        Type t = Tip(ad + "Class") ?? Tip(ad);
        if (t == null) throw new Exception("Tip bulunamadi: " + ad);
        return Activator.CreateInstance(t);
    }

    static object E(string enumAd, string uye)
    {
        Type t = Tip(enumAd);
        if (t == null) throw new Exception("Enum bulunamadi: " + enumAd);
        return Enum.Parse(t, uye);
    }

    static bool Dene(string aciklama, Action is_)
    {
        try { is_(); return true; }
        catch (Exception ex)
        {
            Exception ic = ex is TargetInvocationException && ex.InnerException != null ? ex.InnerException : ex;
            Uyarilar.Add(aciklama + "  (" + ic.Message.Trim() + ")");
            return false;
        }
    }

    static void UyarilariYaz(string klasor)
    {
        if (Uyarilar.Count == 0) return;
        Console.WriteLine();
        Console.WriteLine("ELLE YAPIN (bu Crystal surumunde otomatik yapilamadi):");
        foreach (string u in Uyarilar) Console.WriteLine("  - " + u);
        File.WriteAllLines(Path.Combine(klasor, "elle-yapilacaklar.txt"), Uyarilar.Select(u => "- " + u));
    }

    // ------------------------------------------------------------ belge ve veri

    static void BelgeAc(string bosRpt)
    {
        Console.WriteLine("Rapor olusturuluyor...");
        Exception ilk = null;
        try
        {
            rcd = Yeni("ReportClientDocument");
            rcd.New();
            Console.WriteLine("  sifirdan yeni rapor olusturuldu");
            return;
        }
        catch (Exception ex) { ilk = ex; rcd = null; }

        if (!File.Exists(bosRpt))
            throw new Exception("Bu Crystal surumu sifirdan rapor olusturmaya izin vermedi (" + ilk.Message + ").\n" +
                "Crystal Reports'ta File > New > Blank Report ile bos bir rapor olusturup 'bos.rpt' adiyla\n" +
                "bu programin yanina kaydedin ve tekrar calistirin.");

        rd = Yeni("ReportDocument");
        rd.Load(bosRpt);
        rcd = rd.ReportClientDocument;
        Console.WriteLine("  bos.rpt sablonu acildi");
    }

    static void VeriKaynagiEkle(string xml, string klasor)
    {
        Console.WriteLine("Veri kaynagi ekleniyor...");
        var ds = new DataSet();
        ds.ReadXml(xml, XmlReadMode.ReadSchema);
        if (!ds.Tables.Contains("REPORT_TABLE_NEW")) throw new Exception("XML'de REPORT_TABLE_NEW tablosu yok.");

        // Rapora yalnizca REPORT_TABLE_NEW baglanir (diger tablolar baglantisiz kalip
        // kartezyen carpim yapmasin). LIOX calisirken tum DataSet'i verse de sorun olmaz.
        var tek = new DataSet("NewDataSet");
        tek.Tables.Add(ds.Tables["REPORT_TABLE_NEW"].Copy());
        string tekXml = Path.Combine(klasor, "OrderConfirmation_veri.xml");
        tek.WriteXml(tekXml, XmlWriteMode.WriteSchema);

        bool tamam = false;
        try
        {
            rcd.DatabaseController.AddDataSource(tek);
            tamam = true;
            Console.WriteLine("  ADO.NET DataSet olarak eklendi");
        }
        catch (Exception ex) { Console.WriteLine("  DataSet ile eklenemedi: " + ex.Message); }

        if (!tamam)
        {
            // Yedek yol: ADO.NET (XML) baglantisi
            dynamic logon = Yeni("PropertyBag");
            logon["File Path "] = tekXml;           // anahtardaki sondaki bosluk Crystal'in kendi adlandirmasi
            logon["Internal Connection ID"] = Guid.NewGuid().ToString("B");
            dynamic attr = Yeni("PropertyBag");
            attr["Database DLL"] = "crdb_adoplus.dll";
            attr["QE_DatabaseName"] = "";
            attr["QE_DatabaseType"] = "ADO.NET (XML)";
            attr["QE_LogonProperties"] = logon;
            attr["QE_ServerDescription"] = "NewDataSet";
            attr["QE_SQLDB"] = false;
            attr["SSO Enabled"] = false;
            dynamic ci = Yeni("ConnectionInfo");
            ci.Attributes = attr;
            ci.Kind = E("CrConnectionInfoKindEnum", "crConnectionInfoKindCRQE");
            dynamic tbl = Yeni("Table");
            tbl.Name = "REPORT_TABLE_NEW";
            tbl.Alias = "REPORT_TABLE_NEW";
            tbl.ConnectionInfo = ci;
            rcd.DatabaseController.AddTable(tbl, null);
            Console.WriteLine("  ADO.NET (XML) baglantisi olarak eklendi: " + tekXml);
        }

        dynamic t0 = rcd.Database.Tables[0];
        try { TB = t0.Alias; } catch { }
        Console.WriteLine("  tablo: " + TB + ", alan sayisi: " + t0.DataFields.Count);
    }

    static dynamic Alan(string ad)
    {
        dynamic tablolar = rcd.Database.Tables;
        for (int i = 0; i < tablolar.Count; i++)
        {
            dynamic alanlar = tablolar[i].DataFields;
            for (int j = 0; j < alanlar.Count; j++)
                if (string.Equals((string)alanlar[j].Name, ad, StringComparison.OrdinalIgnoreCase)) return alanlar[j];
        }
        throw new Exception("Alan bulunamadi: " + ad);
    }

    static void GrupVeSiralama()
    {
        Console.WriteLine("Gruplama ve siralama...");
        dynamic g = Yeni("Group");
        g.ConditionField = Alan("ORDER_M_ID");
        rcd.DataDefController.GroupController.Add(-1, g);

        Dene("Siralama: Record Sort Expert'e D_SIRA_NO (artan) ekleyin", () =>
        {
            dynamic s = Yeni("Sort");
            s.SortField = Alan("D_SIRA_NO");
            s.Direction = E("CrSortDirectionEnum", "crSortDirectionAscendingOrder");
            rcd.DataDefController.SortController.Add(-1, s);
        });
    }

    // ------------------------------------------------------------ formuller

    static string F(string alan) { return "{" + TB + "." + alan + "}"; }
    // NULL'a dayanikli, kirpilmis metin
    static string N(string alan) { return "(If IsNull(" + F(alan) + ") Then \"\" Else Trim(" + F(alan) + "))"; }
    static string Sayi(string alan) { return "ToText(" + F(alan) + ", 2, \".\", \",\")"; }

    static readonly List<string[]> FormulTanimlari = new List<string[]>();

    static void Formuller()
    {
        Console.WriteLine("Formuller ekleniyor...");
        var f = FormulTanimlari;
        f.Add(new[] { "Company", "\": \" + " + N("CARI_AD") });
        f.Add(new[] { "FaxNo", "\": \" + (If " + N("CARI_FAX") + " <> \"\" Then " + N("CARI_FAX") + " Else " + N("CARI_TEL") + ")" });
        f.Add(new[] { "Contact", "\": \" + " + N("CARI_YETKILI") });
        f.Add(new[] { "From", "\": \" + " + N("KAYDEDEN_KULLANICI") });
        f.Add(new[] { "Dear",
            "Local StringVar y := " + N("CARI_YETKILI") + ";\r\n" +
            "If y = \"\" Then \"Dear Sir/Madam\"\r\n" +
            "Else \"Dear \" + Split(Trim(Split(y, \",\")[1]), \" \")[1]" });
        f.Add(new[] { "Tarih", "If IsNull(" + F("BELGE_TARIH") + ") Then \"\" Else ToText(" + F("BELGE_TARIH") + ", \"dd/MM/yyyy\")" });
        f.Add(new[] { "RefNo", "If " + N("M_NOT1") + " <> \"\" Then " + N("M_NOT1") + " Else " + N("BELGE_NO") });
        f.Add(new[] { "Sayfa", "ToText(PageNumber, 0) + \"/\" + ToText(TotalPageCount, 0)" });
        f.Add(new[] { "Miktar", Sayi("D_MIKTAR") });
        f.Add(new[] { "BirimFiyat", Sayi("D_BIRIM_FIYAT_HP") });
        f.Add(new[] { "Tutar", Sayi("D_TUTAR_ISKONTOLU_HP") });
        f.Add(new[] { "GenelToplam",
            "ToText(Sum(" + F("D_TUTAR_ISKONTOLU_HP") + ", " + F("ORDER_M_ID") + "), 2, \".\", \",\") + \" \" + " + N("PARA_BIRIM_HP") });
        f.Add(new[] { "Teslim",
            "\"DELIVERY DATE: \" + (If " + N("M_GNL_NOT1") + " <> \"\" Then " + N("M_GNL_NOT1") + "\r\n" +
            "Else If Not IsNull(" + F("TESLIM_TARIH") + ") And Year(" + F("TESLIM_TARIH") + ") > 1900 Then ToText(" + F("TESLIM_TARIH") + ", \"dd/MM/yyyy\")\r\n" +
            "Else \"Within 6 Weeks\")" });
        f.Add(new[] { "Sevk", "If " + N("M_GNL_NOT2") + " <> \"\" Then " + N("M_GNL_NOT2") + " Else \"SHIPING COMPLETE\"" });
        f.Add(new[] { "Odeme",
            "\"Payment: \" + (If " + N("ODEME_PLAN_AD") + " <> \"\" Then " + N("ODEME_PLAN_AD") + "\r\n" +
            "Else If Not IsNull(" + F("VADE_GUN") + ") And " + F("VADE_GUN") + " > 0 Then ToText(" + F("VADE_GUN") + ", 0) + \" DAYS AFTER INVOICE\"\r\n" +
            "Else \"90 DAYS AFTER INVOICE\")" });
        f.Add(new[] { "FirmaAdres", N("FIRMA_ADRES_1") + " + \" \" + " + N("FIRMA_ILCE") + " + \" / \" + " + N("FIRMA_SEHIR") });
        f.Add(new[] { "FirmaIletisim",
            "\"Tel: \" + " + N("FIRMA_TEL") + " + \"  Faks: \" + " + N("FIRMA_FAX") + " + \"  \" + " + N("FIRMA_EMAIL") + " + \"  \" + " + N("FIRMA_WEB_SITE") });

        foreach (string[] t in f) FormulEkle(t[0], t[1]);
    }

    static void FormulEkle(string ad, string metin)
    {
        dynamic ff = Yeni("FormulaField");
        ff.Name = ad;
        ff.Text = metin;
        try { ff.Syntax = E("CrFormulaSyntaxEnum", "crFormulaSyntaxCrystal"); } catch { }
        try { ff.Type = E("CrFieldValueTypeEnum", "crFieldValueTypeStringField"); } catch { }
        rcd.DataDefController.FormulaFieldController.Add(ff);
    }

    static dynamic Formul(string ad)
    {
        dynamic ffs = rcd.DataDefinition.FormulaFields;
        for (int i = 0; i < ffs.Count; i++)
            if (string.Equals((string)ffs[i].Name, ad, StringComparison.OrdinalIgnoreCase)) return ffs[i];
        throw new Exception("Formul bulunamadi: " + ad);
    }

    // ------------------------------------------------------------ sayfa / bolumler

    static void SayfaAyari()
    {
        Dene("Sayfa boyutu: File > Page Setup > A4", () =>
            rcd.PrintOutputController.ModifyPaperSize(E("CrPaperSizeEnum", "crPaperSizePaperA4")));
        Dene("Kenar bosluklari: sol 18, ust 10, sag 15, alt 8 mm", () =>
            rcd.PrintOutputController.ModifyPageMargins(T(18), T(10), T(15), T(8)));
    }

    static dynamic Alan_(string turAdi)
    {
        object tur = E("CrAreaSectionKindEnum", turAdi);
        dynamic alanlar = rcd.ReportDefinition.Areas;
        for (int i = 0; i < alanlar.Count; i++)
            if (Convert.ToInt32(alanlar[i].Kind) == Convert.ToInt32(tur)) return alanlar[i];
        throw new Exception("Bolum bulunamadi: " + turAdi);
    }

    static dynamic Bolum(string turAdi) { return Alan_(turAdi).Sections[0]; }

    static void BolumYukseklik(string turAdi, double mm, string ad)
    {
        Dene(ad + " yuksekligini " + mm + " mm yapin", () =>
        {
            dynamic s = Bolum(turAdi);
            dynamic ctl = rcd.ReportDefController.ReportSectionController;
            try { ctl.SetProperty(s, E("CrReportSectionPropertyEnum", "crReportSectionPropertyHeight"), T(mm)); }
            catch
            {
                dynamic k = s.Clone(true);
                k.Height = T(mm);
                ctl.Modify(s, k);
            }
        });
    }

    static void AlanBicimi(string turAdi, string ad, Action<dynamic> degistir, string aciklama)
    {
        Dene(ad + ": " + aciklama, () =>
        {
            dynamic a = Alan_(turAdi);
            dynamic fmt = a.Format.Clone(true);
            degistir(fmt);
            dynamic ctl = rcd.ReportDefController.ReportAreaController;
            ctl.SetProperty(a, E("CrReportAreaPropertyEnum", "crReportAreaPropertyFormat"), fmt);
        });
    }

    // ------------------------------------------------------------ nesneler

    static dynamic YaziRengi(string font, double pt, bool kalin)
    {
        dynamic f = Yeni("Font");
        f.Name = font;
        try { f.Size = (decimal)pt; } catch { f.Size = (int)Math.Round(pt); }
        f.Bold = kalin;
        dynamic fc = Yeni("FontColor");
        fc.Font = f;
        try { fc.Color = 0u; } catch { }
        return fc;
    }

    static object Hiza(string h)
    {
        switch (h)
        {
            case "R": return E("CrAlignmentEnum", "crAlignmentRightAligned");
            case "C": return E("CrAlignmentEnum", "crAlignmentHorizontalCenter");
            default: return E("CrAlignmentEnum", "crAlignmentLeftAligned");
        }
    }

    static void Bicimle(dynamic o, string hiza, bool kenarlik, bool buyuyebilir, string ad)
    {
        if (hiza != "L")
            Dene(ad + ": hizalama", () => o.Format.HorizontalAlignment = Hiza(hiza));
        if (buyuyebilir)
            Dene(ad + ": Can Grow isaretleyin", () => o.Format.EnableCanGrow = true);
        if (kenarlik)
            Dene(ad + ": dort kenara Single kenarlik verin", () =>
            {
                object tek = E("CrLineStyleEnum", "crLineStyleSingle");
                o.Border.LeftLineStyle = tek;
                o.Border.RightLineStyle = tek;
                o.Border.TopLineStyle = tek;
                o.Border.BottomLineStyle = tek;
            });
    }

    static int sayac;

    static void AlanKoy(dynamic alan, string bolum, double x, double y, double w, double h,
                        double pt = 9, bool kalin = false, string hiza = "L", bool kenarlik = false,
                        bool buyuyebilir = false, string font = "Arial")
    {
        string ad = (string)alan.FormulaForm;
        dynamic fo = Yeni("FieldObject");
        fo.Name = "Alan" + (++sayac);
        fo.DataSourceName = ad;
        fo.FieldValueType = alan.Type;
        fo.Left = T(x); fo.Top = T(y); fo.Width = T(w); fo.Height = T(h);
        Dene(ad + ": yazi tipi " + font + " " + pt + " pt" + (kalin ? " kalin" : ""), () => fo.FontColor = YaziRengi(font, pt, kalin));
        Bicimle(fo, hiza, kenarlik, buyuyebilir, ad);
        rcd.ReportDefController.ReportObjectController.Add(fo, Bolum(bolum), -1);
    }

    static void FormulKoy(string formul, string bolum, double x, double y, double w, double h,
                          double pt = 9, bool kalin = false, string hiza = "L", bool kenarlik = false,
                          bool buyuyebilir = false, string font = "Arial")
    {
        AlanKoy(Formul(formul), bolum, x, y, w, h, pt, kalin, hiza, kenarlik, buyuyebilir, font);
    }

    static void YaziKoy(string metin, string bolum, double x, double y, double w, double h,
                        double pt = 9, bool kalin = false, string hiza = "L", bool kenarlik = false,
                        string font = "Arial")
    {
        try
        {
            dynamic to = Yeni("TextObject");
            to.Name = "Yazi" + (++sayac);
            to.Left = T(x); to.Top = T(y); to.Width = T(w); to.Height = T(h);
            dynamic fc = YaziRengi(font, pt, kalin);
            dynamic el = Yeni("ParagraphTextElement");
            el.Text = metin;
            el.Kind = E("CrParagraphElementKindEnum", "crParagraphElementKindText");
            el.FontColor = fc;
            dynamic els = Yeni("ParagraphElements");
            els.Add(el);
            dynamic p = Yeni("Paragraph");
            p.ParagraphElements = els;
            p.Alignment = Hiza(hiza);
            dynamic ps = Yeni("Paragraphs");
            ps.Add(p);
            to.Paragraphs = ps;
            to.FontColor = fc;
            Bicimle(to, hiza, kenarlik, false, "\"" + metin + "\"");
            rcd.ReportDefController.ReportObjectController.Add(to, Bolum(bolum), -1);
        }
        catch (Exception ex)
        {
            // Yedek: sabit metni formul alani olarak koy
            string ad = "Metin" + (++sayac);
            Console.WriteLine("  metin nesnesi eklenemedi, formul kullaniliyor (" + ex.Message + ")");
            FormulEkle(ad, "\"" + metin.Replace("\"", "\"\"") + "\"");
            FormulKoy(ad, bolum, x, y, w, h, pt, kalin, hiza, kenarlik, false, font);
        }
    }

    static void ResimKoy(string dosya, string bolum, double x, double y, double w, double h)
    {
        string yol = Path.Combine(GorselKlasor, dosya);
        Dene(dosya + ": Insert > Picture ile ekleyin (" + w + "x" + h + " mm)", () =>
        {
            if (!File.Exists(yol)) throw new Exception("dosya yok: " + yol);
            dynamic ctl = rcd.ReportDefController.ReportObjectController;
            dynamic po = ctl.ImportPicture(yol, Bolum(bolum), T(x), T(y));
            Dene(dosya + ": boyutu " + w + "x" + h + " mm yapin", () =>
            {
                dynamic k = po.Clone(true);
                k.Width = T(w); k.Height = T(h);
                ctl.Modify(po, k);
            });
        });
    }

    static void CizgiKoy(string bolum, double x1, double y1, string bitisBolum, double x2, double y2, string ad)
    {
        Dene(ad, () =>
        {
            dynamic bas = Bolum(bolum), bit = Bolum(bitisBolum);
            dynamic lo = Yeni("LineObject");
            lo.Name = "Cizgi" + (++sayac);
            lo.Left = T(x1); lo.Top = T(y1); lo.Right = T(x2); lo.Bottom = T(y2);
            lo.SectionName = bas.Name;
            lo.EndSectionName = bit.Name;
            lo.LineStyle = E("CrLineStyleEnum", "crLineStyleSingle");
            try { lo.LineThickness = 10; } catch { }
            try { lo.LineColor = 0u; } catch { }
            rcd.ReportDefController.ReportObjectController.Add(lo, bas, -1);
        });
    }

    // ------------------------------------------------------------ yerlesim

    static void Yerlesim()
    {
        Console.WriteLine("Yerlesim kuruluyor...");
        const string RH = "crAreaSectionKindReportHeader", PH = "crAreaSectionKindPageHeader",
                     GH = "crAreaSectionKindGroupHeader", DT = "crAreaSectionKindDetail",
                     GF = "crAreaSectionKindGroupFooter", RF = "crAreaSectionKindReportFooter",
                     PF = "crAreaSectionKindPageFooter";

        BolumYukseklik(PH, 40, "Page Header");
        BolumYukseklik(GH, 48, "Group Header #1");
        BolumYukseklik(DT, 4.5, "Details");
        BolumYukseklik(GF, 80, "Group Footer #1");
        BolumYukseklik(PF, 22, "Page Footer");

        AlanBicimi(RH, "Report Header", f => f.EnableSuppress = true, "Suppress isaretleyin");
        AlanBicimi(RF, "Report Footer", f => f.EnableSuppress = true, "Suppress isaretleyin");
        AlanBicimi(GF, "Group Footer #1", f => { f.EnableNewPageAfter = true; f.EnableResetPageNumberAfter = true; },
                   "New Page After ve Reset Page Number After isaretleyin (son sayfada bos sayfa cikarsa New Page After formulune: Not OnLastRecord)");
        AlanBicimi(GF, "Group Footer #1", f => f.EnableKeepTogether = true, "Keep Together isaretleyin");

        // ---- Page Header: logo, baslik, sag panel
        ResimKoy("logo.jpg", PH, (GenislikMM - 60) / 2, 0, 60, 17.8);
        YaziKoy("ORDER CONFIRMATION", PH, 0, 20, 150, 9, 17, true, "C");
        YaziKoy("Date:", PH, PanelX, 13, PanelW, 4, 7.5, true);
        FormulKoy("Tarih", PH, PanelX, 17, PanelW, 4, 7.5);
        YaziKoy("Ref. No:", PH, PanelX, 23, PanelW, 4, 7.5, true);
        FormulKoy("RefNo", PH, PanelX, 27, PanelW, 4, 7.5);
        YaziKoy("Page:", PH, PanelX, 33, PanelW, 4, 7.5, true);
        FormulKoy("Sayfa", PH, PanelX, 37, PanelW, 3, 7.5);
        CizgiKoy(PH, CizgiX, 10, PF, CizgiX, 0, "Sag paneli ayiran dikey cizgiyi (x=151 mm) Page Header'dan Page Footer'a cizin");

        // ---- Group Header: firma bilgileri, hitap, tablo basligi
        string[] etiket = { "Company", "Fax No", "Contact", "From", "Subject" };
        for (int i = 0; i < etiket.Length; i++)
        {
            double y = i * 4.8;
            YaziKoy(etiket[i], GH, 0, y, 20, 4.5, 9, true);
            if (i < 4) FormulKoy(new[] { "Company", "FaxNo", "Contact", "From" }[i], GH, 20, y, 128, 4.5);
            else YaziKoy(": ORDER", GH, 20, y, 128, 4.5);
        }
        FormulKoy("Dear", GH, 0, 29, 100, 4.5, 9, true);
        YaziKoy("Below pumps are our order.", GH, 0, 35, 100, 4.5);
        string[] baslik = { "STOCK CODE", "DESCRIPTIONS", "QTY", "U. PRICE", "T. PRICE" };
        for (int i = 0; i < baslik.Length; i++)
            YaziKoy(baslik[i], GH, SutunX[i], 43, SutunW[i], 4.5, 7.5, false, "L", true);

        // ---- Details
        AlanKoy(Alan("D_STOK_HIZMET_KOD"), DT, SutunX[0], 0, SutunW[0], 4.5, 7.5, false, "L", true, true);
        AlanKoy(Alan("D_STOK_HIZMET_AD"), DT, SutunX[1], 0, SutunW[1], 4.5, 7.5, false, "L", true, true);
        FormulKoy("Miktar", DT, SutunX[2], 0, SutunW[2], 4.5, 7.5, false, "R", true, true);
        FormulKoy("BirimFiyat", DT, SutunX[3], 0, SutunW[3], 4.5, 7.5, false, "R", true, true);
        FormulKoy("Tutar", DT, SutunX[4], 0, SutunW[4], 4.5, 7.5, false, "R", true, true);

        // ---- Group Footer: toplam, notlar, imza, kase
        FormulKoy("GenelToplam", GF, 118, 0, 30, 4.5, 7.5, false, "R", true);
        FormulKoy("Teslim", GF, 0, 12, 140, 4.5, 9, true);
        FormulKoy("Sevk", GF, 0, 18, 140, 4.5, 9, true);
        YaziKoy("Please confirm this order", GF, 0, 24, 140, 4.5);
        FormulKoy("Odeme", GF, 0, 38, 140, 4.5, 9, true);
        YaziKoy("Best Regards.", GF, 0, 44, 100, 4.5, 9, true);
        AlanKoy(Alan("KAYDEDEN_KULLANICI"), GF, 0, 50, 100, 4.5, 9, true);
        AlanKoy(Alan("KAYDEDEN_KUL_NOTE1"), GF, 0, 54.5, 100, 4, 8);
        ResimKoy("kase.jpg", GF, 0, 60, 45, 17.8);

        // ---- Page Footer
        YaziKoy("F7.04-02 Rev.0", PF, 0, 0, 40, 4.5, 9, false, "L", false, "Times New Roman");
        AlanKoy(Alan("FIRMA_AD"), PF, 0, 7, GenislikMM, 3.8, 7, true, "C");
        FormulKoy("FirmaAdres", PF, 0, 11, GenislikMM, 3.8, 7, false, "C");
        FormulKoy("FirmaIletisim", PF, 0, 15, GenislikMM, 3.8, 7, false, "C");
    }

    static void Kaydet(string klasor)
    {
        string ad = "OrderConfirmation.rpt";
        string yol = Path.Combine(klasor, ad);
        Console.WriteLine("Kaydediliyor: " + yol);
        if (File.Exists(yol)) File.Delete(yol);
        try
        {
            object konum = klasor.TrimEnd('\\', '/');
            int secenek = 0;
            try { secenek = Convert.ToInt32(E("CdReportClientDocumentSaveAsOptionsEnum", "cdReportClientDocumentSaveAsOverwriteExisting")); } catch { }
            rcd.SaveAs(ad, ref konum, secenek);
        }
        catch (Exception ex)
        {
            if (rd == null) throw;
            Console.WriteLine("  RAS SaveAs olmadi (" + ex.Message + "), ReportDocument.SaveAs deneniyor");
            rd.SaveAs(yol);
        }
        if (!File.Exists(yol)) throw new Exception("Kayit tamamlandi gorunuyor ama dosya yok: " + yol);
        Console.WriteLine();
        Console.WriteLine("TAMAM: " + yol);
    }
}
