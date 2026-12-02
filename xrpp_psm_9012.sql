CREATE OR REPLACE FUNCTION uyumsoft.xrpp_psm_9012 (
  puserid integer,
  pordermid integer,
  pcocode varchar,
  pbranchcodes varchar,
  ptcatcode1s varchar,
  ptcatcode2s varchar,
  pentitycodef varchar,
  pentitycodel varchar,
  pitemcodef varchar,
  pitemcodel varchar,
  pwhousecodes varchar,
  pdoctracodes varchar,
  psalespersoncodef varchar,
  psalespersoncodel varchar,
  pdocnof varchar,
  pdocnol varchar,
  pdocdatef timestamp,
  pdocdatel timestamp,
  ppurchasesales integer,
  preportlinetype integer,
  preportopenclose integer,
  plangid integer,
  out report_criteria refcursor,
  out report_table refcursor
)
RETURNS record LANGUAGE 'plpgsql'
VOLATILE
CALLED ON NULL INPUT
SECURITY DEFINER
PARALLEL UNSAFE
COST 100
AS
$body$
BEGIN
---------------------------------------------------------------------------------------------------
OPEN REPORT_CRITERIA  FOR
---------------------------------------------------------------------------------------------------
SELECT
pCoCode                                              		AS "FIRMA_KOD",
pBranchCodeS                                         		AS "ISYERI_KOD",
COALESCE(pEntityCodeF,'BASTAN')                             AS "KART_BASLANGIC",
COALESCE(pEntityCodeL,'SONA')                               AS "KART_BITIS",
COALESCE(pSalesPersonCodeF,'BASTAN')                        AS "SATICI_BASLANGIC",
COALESCE(pSalesPersonCodeL,'SONA')                          AS "SATICI_BITIS",
COALESCE(pDocDateF, TO_DATE('01.01.0001', 'DD.MM.YYYY'))    AS "BELGE_TARIH_BASLANGIC",
COALESCE(pDocDateL, TO_DATE('31.12.9999', 'DD.MM.YYYY'))    AS "BELGE_TARIH_BITIS",
COALESCE(pDocNoF,'BASTAN')                                  AS "BELGE_NO_BASLANGIC",
COALESCE(pDocNoL,'SONA')                                    AS "BELGE_NO_BITIS",
COALESCE(pDocTraCodeS, 'HEPSI')                             AS "HAREKET_KODLARI",
CASE  pReportLineType
  WHEN 1  THEN 'S'
  WHEN 3  THEN 'H'
END                                                  		AS "SATIR_TIP",
CASE pReportOpenClose
  WHEN 0  THEN 'HEPSI'
  WHEN 1  THEN 'AÇIK'
  WHEN 2  THEN 'KAPALI'
  ELSE ''
END                                                  		AS "ACIK_KAPALI_DURUM",
CASE pPurchaseSales
   WHEN 1 THEN 'SATINALMA'
   WHEN 2 THEN 'SATIS'
END                                                  		AS "ALIS_SATIS_DURUM"
FROM DUAL;
---------------------------------------------------------------------------------------------------
OPEN REPORT_TABLE FOR
---------------------------------------------------------------------------------------------------
WITH
branch_filter AS (
    SELECT code FROM rp_split(pBranchCodes) WHERE pBranchCodes IS NOT NULL
),
tcat1_filter AS (
    SELECT code FROM rp_split(pTCatCode1S) WHERE pTCatCode1S IS NOT NULL
),
tcat2_filter AS (
    SELECT code FROM rp_split(pTCatCode2S) WHERE pTCatCode2S IS NOT NULL
),
doc_tra_filter AS (
    SELECT code FROM rp_split(pDocTraCodes) WHERE pDocTraCodes IS NOT NULL
),
whouse_filter AS (
    SELECT code FROM rp_split(pWhouseCodes) WHERE pWhouseCodes IS NOT NULL
),
filtered_orders AS (
    /* pOrderMId dolu ise sadece ilgili sipariş satırları alınır. OR kaldırıldığı için index kullanımı kolaylaşır. */
    SELECT ORD.ORDER_D_ID
    FROM PSMT_ORDER_D ORD
    WHERE pOrderMId IS NOT NULL
      AND ORD.ORDER_M_ID = pOrderMId

    UNION ALL

    /* pOrderMId boş ise rapor kriterleriyle önce sipariş satırları daraltılır, sonra ana SELECT joinleri çalışır. */
    SELECT ORD.ORDER_D_ID
    FROM PSMT_ORDER_D ORD
    INNER JOIN PSMT_ORDER_M ORM ON ORD.ORDER_M_ID = ORM.ORDER_M_ID
    INNER JOIN GNLD_COMPANY CMP ON ORM.CO_ID = CMP.CO_ID
    INNER JOIN GNLD_BRANCH BRA ON ORM.BRANCH_ID = BRA.BRANCH_ID
    INNER JOIN GNLD_DOC_TRA GDT ON ORM.DOC_TRA_ID = GDT.DOC_TRA_ID
    LEFT JOIN INVD_WHOUSE WHO ON ORD.WHOUSE_ID = WHO.WHOUSE_ID
    INNER JOIN INVW_ITEM_TABLES IIT ON ORD.DCARD_ID = IIT.DCARD_ID AND ORD.LINE_TYPE = IIT.LINETYPE
    LEFT JOIN GNLD_CATEGORY OK1 ON ORD.CAT_CODE1_ID = OK1.CAT_CODE_ID
    LEFT JOIN GNLD_CATEGORY OK2 ON ORD.CAT_CODE2_ID = OK2.CAT_CODE_ID
    WHERE pOrderMId IS NULL
      AND (CMP.CO_CODE = pCoCode OR pCoCode IS NULL)
      AND (pBranchCodes IS NULL OR EXISTS (SELECT 1 FROM branch_filter BF WHERE BF.code = BRA.BRANCH_CODE))
      AND (pTCatCode2S IS NULL OR EXISTS (SELECT 1 FROM tcat2_filter T2 WHERE T2.code = OK2.CAT_CODE))
      AND (pTCatCode1S IS NULL OR EXISTS (SELECT 1 FROM tcat1_filter T1 WHERE T1.code = OK1.CAT_CODE))
      AND (pDocTraCodes IS NULL OR EXISTS (SELECT 1 FROM doc_tra_filter DF WHERE DF.code = GDT.DOC_TRA_CODE))
      AND (IIT.DCARD_CODE >= pItemCodeF OR pItemCodeF IS NULL)
      AND (IIT.DCARD_CODE <= pItemCodeL OR pItemCodeL IS NULL)
      AND (pWhouseCodes IS NULL OR EXISTS (SELECT 1 FROM whouse_filter WF WHERE WF.code = WHO.WHOUSE_CODE))
      AND (ORM.DOC_DATE >= pDocDateF OR pDocDateF IS NULL)
      AND (ORM.DOC_DATE <= pDocDateL OR pDocDateL IS NULL)
      AND (ORM.DOC_NO >= pDocNoF OR pDocNoF IS NULL)
      AND (ORM.DOC_NO <= pDocNoL OR pDocNoL IS NULL)
)
SELECT
-------------------------------ID BİLGİLRİ-----------------------------------------------------------------
ORM.ORDER_M_ID                                                                              AS "ORDER_M_ID",
ORD.ORDER_D_ID                                                                              AS "ORDER_D_ID",
-------------------------------FİRMA İŞYERİ BİLGİLERİ------------------------------------------------------
CMP.CO_ID                                                                                   AS "FIRMA_ID",
CMP.CO_CODE                                                                                 AS "FIRMA_KOD",
coalesce(CMP.CO_DESC,'')                                                                    AS "FIRMA_AD",
coalesce(BRA.BRANCH_CODE,'')                                                                AS "ISYERI_KOD",
coalesce(BRA.BRANCH_DESC,'')                                                                AS "ISYERI_AD",
CMP.ADDRESS1                                                                                AS "FIRMA_ADRES_1",
CMP.ADDRESS2                                                                                AS "FIRMA_ADRES_2",
CMP.ADDRESS3                                                                                AS "FIRMA_ADRES_3",
CMP.FAX                                                                                     AS "FIRMA_FAX",
CMP.TEL1                                                                                    AS "FIRMA_TEL",
CMP.EMAIL                                                                                   AS "FIRMA_EMAIL",
CMP.WEB_SITE                                                                                AS "FIRMA_WEB_SITE",
CUL.COUNTRY_NAME                                                                            AS "FIRMA_ULKE",
CSH.CITY_NAME                                                                               AS "FIRMA_SEHIR",
CIL.TOWN_NAME                                                                               AS "FIRMA_ILCE",
CMP.TAX_NO                                                                                  AS "FIRMA_VERGI_NO",
CMP.IDENTIFY_NO																				AS "FIRMA_TC_NO",
CTX.TAX_OFFICE_CODE                                                                         AS "FIRMA_VERGIDAIRESI_KOD",
CTX.DESCRIPTION                                                                             AS "FIRMA_VERGIDAIRESI_AD",
coalesce(YPB.CUR_CODE,'')                                                                   AS "PARA_BIRIM_YP",
coalesce(HPM.CUR_CODE,'')                                                                   AS "PARA_BIRIM_HP",
-------------------------------SİPARİŞ MASTER BİLGİLERİ----------------------------------------------------
CASE
    WHEN pLangId = 66 THEN
        CASE ORM.PURCHASE_SALES
            WHEN 1 THEN 'PURCHASE ORDER'
            WHEN 2 THEN 'SALES ORDER'
        END
    ELSE
        CASE ORM.PURCHASE_SALES
            WHEN 1 THEN 'SATINALMA SİPARİŞİ'
            WHEN 2 THEN 'SATIŞ SİPARİŞİ'
        END
END 																						AS "ALIS_SATIS",
ORM.DOC_DATE                                                                                AS "BELGE_TARIH",
coalesce(ORM.DOC_NO, '')                                                                    AS "BELGE_NO",
coalesce(GDT.DOC_TRA_CODE, '')                                                              AS "HAREKET_KOD",
coalesce(GDT.DESCRIPTION,'')                                                                AS "HAREKET_AD",
ORM.ENTITY_ID																				AS "ENTITY_ID",
coalesce(ENT.ENTITY_CODE, '')                                                               AS "CARI_KOD",
coalesce(ENL.ENTITY_NAME,ENT.ENTITY_NAME)                                                   AS "CARI_AD",
coalesce(ENT.TEL1, '')                                                                      AS "CARI_TEL",
coalesce(ENT.FAX, '')                                                                       AS "CARI_FAX",
coalesce(ENT.MOBILE_TEL,'')                                                                 AS "CARI_GSM",
coalesce(ENT.EMAIL,'')                                                                      AS "CARI_EMAIL",
coalesce(ENT.WEB_SITE,'')                                                                   AS "CARI_WEB_SITE",
coalesce(ENT.TAX_NO, '')                                                                    AS "CARI_VERGI_NO",
coalesce(ENT.IDENTIFY_NO,'')                                                                AS "CARI_TC_NO",
coalesce(ETX.TAX_OFFICE_CODE,'')                                                            AS "CARI_VERGIDAIRESI_KODU",
coalesce(ETX.DESCRIPTION,'')                                                                AS "CARI_VERGIDAIRESI_ADI",
coalesce(TO_CHAR(ENT.ADDRESS1),TO_CHAR(ORM.ADDRESS1),TO_CHAR(''))                           AS "CARI_ADRES1",
coalesce(TO_CHAR(ENT.ADDRESS2),TO_CHAR(ORM.ADDRESS2),TO_CHAR(''))                           AS "CARI_ADRES2",
coalesce(TO_CHAR(ENT.ADDRESS3),TO_CHAR(ORM.ADDRESS3),TO_CHAR(''))                           AS "CARI_ADRES3",
coalesce(ESH.CITY_NAME,'')                                                                  AS "CARI_IL_ADI",
coalesce(EIL.TOWN_NAME,'')                                                                  AS "CARI_ILCE_ADI",
coalesce(EUL.COUNTRY_NAME,'')                                                               AS "CARI_ULKE_AD",
ENT.ADD_STRING01																			AS "CARI_EK_ACIKLAMA_1",
ENT.ADD_STRING02																			AS "CARI_EK_ACIKLAMA_2",
ENT.ADD_STRING03																			AS "CARI_EK_ACIKLAMA_3",
ENT.ADD_STRING04																			AS "CARI_EK_ACIKLAMA_4",
ENT.ADD_STRING05																			AS "CARI_EK_ACIKLAMA_5",
ENT.ADD_STRING06																			AS "CARI_EK_ACIKLAMA_6",
ENT.ADD_STRING07																			AS "CARI_EK_ACIKLAMA_7",
ENT.ADD_STRING08																			AS "CARI_EK_ACIKLAMA_8",
ENT.ADD_STRING09																			AS "CARI_EK_ACIKLAMA_9",
ENT.ADD_STRING10																			AS "CARI_EK_ACIKLAMA_10",
MET.DESCRIPTION                                                                             AS "ODEME_SEKIL_AD",
MET.PAYMENT_METHOD_CODE                                                                     AS "ODEME_SEKIL_KOD",
TRA.TRANSPORT_TYPE_CODE                                                                     AS "MAKLIYE_SEKIL_KOD",
TRA.DESCRIPTION                                                                             AS "NAKLIYE_SEKIL_AD",
PTA.TRANSPORTER_CODE                                                                        AS "NAKLIYECI_KOD",
PTA.TRANSPORTER_NAME                                                                        AS "NAKLIYECI_UNVAN",
TES.NAME                                                                                    AS "TESLIM_SEKIL_KOD",
TES.DESCRIPTION                                                                             AS "TESLIM_SEKIL_AD",
ORM.DELIVERY_DATE                                                                           AS "TESLIM_TARIH",
CASE
	WHEN ORM.DUE_DATE =TO_DATE('01.01.0001','DD.MM.YYYY') THEN ORM.DOC_DATE+ Coalesce(ORM.DUE_DAY,0)*INTERVAL '1 DAY'
    ELSE ORM.DUE_DATE
END																							AS "VADE_TARIH",
ORM.DUE_DAY                                                                                 AS "VADE_GUN",
ORM.SHIPPING_DATE                                                                           AS "SEVK_TARIH",
coalesce(SPM.SALES_PERSON_CODE,'')                                                          AS "SATIS_TEMSILCISI_KODU",
STM.EMAIL                                                                                   AS "SATIS_TEMSILCISI_EMAIL",
coalesce(STM.CONTACT_NAME,'')                                                               AS "SATIS_TEMSILCISI_ADI",
PLA.PAYMENT_PLAN_CODE                                                                       AS "ODEME_PLAN_KOD",
PLA.DESCRIPTION                                                                             AS "ODEME_PLAN_AD",
ORM.NOTE1                                                                                   AS "M_NOT1",
ORM.NOTE2                                                                                   AS "M_NOT2",
ORM.NOTE3                                                                                   AS "M_NOT3",
ORM.SHIPPING_ADDRESS1                                                                       AS "SEVK_ADRES_1",
ORM.SHIPPING_ADDRESS2                                                                       AS "SEVK_ADRES_2",
ORM.SHIPPING_ADDRESS3                                                                       AS "SEVK_ADRES_3",
OUL.COUNTRY_NAME                                                                            AS "SEVK_CARI_ULKE",
OSH.CITY_NAME                                                                               AS "SEVK_CARI_IL",
OIL.TOWN_NAME                                                                               AS "M_SEVK_CARI_ILCE",
ENT2.ENTITY_CODE                                                                            AS "SEVK_CARI_KOD",
ENT2.ENTITY_NAME                                                                            AS "SEVK_CARI_ADI",
ORM.ENTITY_CONTACT 																			AS "M_YETKILI",
ORM.entity_mail    																			AS "M_YETKILI_EMAIL",
ORM.entity_tel1    																			AS "M_YETKILI_TEL1",
ORM.entity_tel2    																			AS "M_YETKILI_TEL2",
coalesce(ORM.GNL_NOTE1,'')                                                                  AS "M_GNL_NOT1",
coalesce(ORM.GNL_NOTE2,'')                                                                  AS "M_GNL_NOT2",
coalesce(ORM.GNL_NOTE3,'')                                                                  AS "M_GNL_NOT3",
coalesce(ORM.GNL_NOTE4,'')                                                                  AS "M_GNL_NOT4",
coalesce(ORM.GNL_NOTE5,'')                                                                  AS "M_GNL_NOT5",
coalesce(ORM.GNL_NOTE6,'')                                                                  AS "M_GNL_NOT6",
coalesce(ORM.GNL_NOTE7,'')                                                                  AS "M_GNL_NOT7",
coalesce(ORM.GNL_NOTE8,'')                                                                  AS "M_GNL_NOT8",
coalesce(ORM.GNL_NOTE9,'')                                                                  AS "M_GNL_NOT9",
coalesce(ORM.GNL_NOTE10,'')                                                                 AS "M_GNL_NOT10",
ORM.DISC0_RATE                                                                              AS "M_ISK_0_ORAN",
ORM.DISC1_RATE                                                                              AS "M_ISK_1_ORAN",
ORM.DISC2_RATE                                                                              AS "M_ISK_2_ORAN",
ORM.DISC3_RATE                                                                              AS "M_ISK_3_ORAN",
ORM.AMT_RECEIPT                                                                             AS "M_SIPARIS_TUTARI_YP",
ORM.AMT                                                                                     AS "M_TUTAR_YP",
ORM.AMT_DISC0                                                                               AS "M_TUTAR_ISK_0_YP",
ORM.AMT_DISC_TOTAL                                                                          AS "M_TUTAR_ISK_TOPLAM_YP",
ORM.AMT_OTV                                                                                 AS "M_TUTAR_OTV_YP",
ORM.AMT_VAT                                                                                 AS "M_TUTAR_KDV_YP",
ORM.AMT_VAT_DISC                                                                            AS "M_TUTAR_TEVKIFAT_YP",
ORM.AMT_OIV                                                                                 AS "M_TUTAR_OIV_YP",
ORM.AMT_OTHER_TAX                                                                           AS "M_TUTAR_DIGER_VERGI_YP",
ORM.AMT_RECEIPT_TRA                                                                         AS "M_SIPARIS_TUTARI_HP",
ORM.AMT_TRA                                                                                 AS "M_TUTAR_HP",
ORM.AMT_DISC0_TRA                                                                           AS "M_TUTAR_ISK_0_HP",
ORM.AMT_DISC_TOTAL_TRA                                                                      AS "M_TUTAR_ISK_TOPLAM_HP",
ORM.AMT_OTV_TRA                                                                             AS "M_TUTAR_OTV_HP",
ORM.AMT_VAT_TRA                                                                             AS "M_TUTAR_KDV_HP",
ORM.AMT_VAT_DISC_TRA                                                                        AS "M_TUTAR_TEVKIFAT_HP",
ORM.AMT_OIV_TRA                                                                             AS "M_TUTAR_OIV_HP",
ORM.AMT_OTHER_TAX_TRA                                                                       AS "M_TUTAR_DIGER_VERGI_HP",
coalesce(ORM.IS_LOCAL_CUR_ACTION,0)                                                         AS "YP_FINANSA_TASINSIN",
ORD.CUR_RATE_TRA																			AS "M_KUR",
FBA.BANK_ACC_NO                                                                             AS "ARACI_BANKA_KOD",
FBA.DESCRIPTION                                                                             AS "ARACI_BANKA_AD",
FBA.IBAN_NO                                                                                 AS "ARACI_BANKA_IBAN",
FBC.CUR_CODE                                                                                AS "ARACI_BANKA_KUR_KOD",
ORM.ISSUING_BANK_REF                                                                        AS "ARACI_BANKA_REF_NO",
FBA.SWIFT_NO																				AS "ARACI_SWIFT",
MBK.BANK_ACC_NO                                                                             AS "MUHABIR_BANKA_KOD",
MBK.DESCRIPTION                                                                             AS "MUHABIR_BANKA_AD",
MBK.IBAN_NO                                                                                 AS "MUHABIR_BANKA_IBAN",
MBC.CUR_CODE                                                                                AS "MUHABIR_BANKA_KUR_KOD",
ORM.ADVISING_BANK_REF                                                                       AS "MUHABIR_BANKA_REF_NO",
MBK.SWIFT_NO																				AS "MUHABIR_SWIFT",
-------------------------------SİPARİŞ DETAY BİLGİLERİ------------------------------------------------------
ORD.LINE_NO                                                                                 AS "D_SIRA_NO",
CASE ORD.LINE_TYPE WHEN 1 THEN 'S' WHEN 3 THEN 'H' END                                      AS "D_SATIR_TIP",
coalesce(WHO.WHOUSE_CODE,'')                                                                AS "D_DEPO_KOD",
coalesce(WHO.DESCRIPTION,'')                                                                AS "D_DEPO_AD",
coalesce(IIT.DCARD_CODE,'')                                                                 AS "D_STOK_HIZMET_KOD",
coalesce(IIL.DCARD_NAME,IIT.DCARD_NAME)                                                     AS "D_STOK_HIZMET_AD",
coalesce(IIL.DCARD_NAME2,IIL.DCARD_NAME2)                                                   AS "D_STOK_HIZMET_AD_2",
coalesce(IIT.DCARD_CODE2,'')                                                                AS "D_STOK_HIZMET_KOD_2",
ORD.ITEM_NAME_MANUAL                                                                        AS "D_MANUEL_STOK_AD",
coalesce(RFD.CROSS_DESC,'')                                                                 AS "D_CAPRAZ_STOK_AD",
coalesce(RFD.CROSS_CODE,'')                                                                 AS "D_CAPRAZ_STOK_KOD",
ITE.NET_WEIGHT                                                                              AS "D_STOK_NET_AGIRLIK",
ITE.ORIGINAL_CODE                                                                           AS "ORJINAL_KOD",
coalesce(HBL.UNIT_CODE,HBR.UNIT_CODE)                                                       AS "D_BIRIM_KOD",
UN2.UNIT_CODE																				AS "D_BIRIM_KOD_2",
coalesce(SBL.UNIT_CODE,SBL.UNIT_CODE)                                                       AS "D_BIRIM_KOD_PRM",
coalesce(HPM.CUR_CODE,HPD.CUR_CODE)                                                         AS "D_PARA_BIRIMI_HP",
coalesce(ORD.CUR_RATE_TRA,ORM.CUR_RATE_TRA)                                                 AS "D_KUR",
ORD.QTY                                                                                     AS "D_MIKTAR",
ORD.QTY2																					AS "D_MIKTAR_2",
ORD.QTY_PRM                                                                                 AS "D_MIKTAR_PRM",
ORD.QTY_SHIPPING                                                                            AS "D_MIKTAR_SEVK",
ORD.QTY_FREE_PRM                                                                            AS "D_BAGIMSIZ_MIKTAR_1",
ORD.QTY_FREE_SEC                                                                            AS "D_BAGIMSIZ_MIKTAR_2",
ORD.UNIT_PRICE                                                                              AS "D_BIRIM_FIYAT_YP",
ORD.DISC1_RATE                                                                              AS "D_ORAN_ISKONTO1",
ORD.AMT                                                                                     AS "D_TUTAR_HAREKET_YP",
ORD.AMT_DISC0                                                                               AS "D_TUTAR_ISK_0_YP",
ORD.AMT_DISC1                                                                               AS "D_TUTAR_ISK_1_YP",
ORD.AMT_DISC2                                                                               AS "D_TUTAR_ISK_2_YP",
ORD.AMT_DISC3                                                                               AS "D_TUTAR_ISK_3_YP",
ORD.AMT_DISC4                                                                               AS "D_TUTAR_ISK_4_YP",
ORD.AMT_DISC5                                                                               AS "D_TUTAR_ISK_5_YP",
ORD.AMT_DISC6                                                                               AS "D_TUTAR_ISK_6_YP",
ORD.AMT_DISC                                                                                AS "D_TUTAR_ISK_TOPLAM_YP",
ORD.AMT_WITH_DISC                                                                           AS "D_TUTAR_ISKONTOLU_YP",
ORD.AMT_MAKTU_OTV                                                                           AS "D_TUTAR_MAKTU_OTV_YP",
ORD.AMT_OTV                                                                                 AS "D_TUTAR_OTV_YP",
ORD.AMT_VAT                                                                                 AS "D_TUTAR_KDV_YP",
ORD.AMT_VAT_DISC                                                                            AS "D_TUTAR_TEVKIFAT_YP",
ORD.UNIT_PRICE_TRA                                                                          AS "D_BIRIM_FIYAT_HP",
ORD.AMT_TRA                                                                                 AS "D_TUTAR_HAREKET_HP",
ORD.AMT_DISC0_TRA                                                                           AS "D_TUTAR_ISK_0_HP",
ORD.AMT_DISC1_TRA                                                                           AS "D_TUTAR_ISK_1_HP",
ORD.AMT_DISC2_TRA                                                                           AS "D_TUTAR_ISK_2_HP",
ORD.AMT_DISC3_TRA                                                                           AS "D_TUTAR_ISK_3_HP",
ORD.AMT_DISC4_TRA                                                                           AS "D_TUTAR_ISK_4_HP",
ORD.AMT_DISC5_TRA                                                                           AS "D_TUTAR_ISK_5_HP",
ORD.AMT_DISC6_TRA                                                                           AS "D_TUTAR_ISK_6_HP",
ORD.AMT_DISC_TRA                                                                            AS "D_TUTAR_ISK_TOPLAM_HP",
ORD.AMT_WITH_DISC_TRA                                                                       AS "D_TUTAR_ISKONTOLU_HP",
round(ORD.AMT_MAKTU_OTV/ORD.CUR_RATE_TRA,8)                                                 AS "D_TUTAR_MAKTU_OTV_HP",
round(ORD.AMT_OTV/ORD.CUR_RATE_TRA,8)                                                       AS "D_TUTAR_OTV_HP",
round(ORD.AMT_VAT/ORD.CUR_RATE_TRA,8)                                                       AS "D_TUTAR_KDV_HP",
coalesce(FCL.DESCRIPTION,'')                                                                AS "D_KAR_MERKEZI_ADI",
coalesce(FCC.COST_CENTER_CODE, '')                                                          AS "D_KAR_MERKEZI_KODU",
coalesce(ANA.ANALYSIS_CODE,'')                                                              AS "D_ANALIZ_KOD",
coalesce(ANL.DESCRIPTION,'')                                                                AS "D_ANALIZ_AD",
coalesce(FPM.PROJECT_CODE,'')                                                               AS "D_PROJE_KOD",
coalesce(FPM.DESCRIPTION,'')                                                                AS "D_PROJE_AD",
ORD.NOTE1                                                                                   AS "D_NOT1",
ORD.NOTE2                                                                                   AS "D_NOT2",
ORD.NOTE3                                                                                   AS "D_NOT3",
ord.zz_transferno                                                                           AS d_transfer,
CASE ORD.ORDER_STATUS WHEN 1 THEN 'ACIK' WHEN 2 THEN 'KAPALI' END                           AS "D_SIPARIS_DURUM",
CASE ORD.VAT_STATUS WHEN 1 THEN 'DAHIL' WHEN 2 THEN 'HARIC' END                             AS "D_KDV_DURUM",
ORD.VAT_RATE                                                                                AS "D_ORAN_KDV",
ORD.VAT_DISC_RATE                                                                           AS "D_ORAN_TEVKIVAT",
ORD.OIV_RATE                                                                                AS "D_ORAN_OIV",
ORD.OTV_RATE                                                                                AS "D_ORAN_OTV",
-----------------------------------STOK OZELLIKLERI------------------------------------------------------
IA1.ITEM_ATTRIBUTE_CODE																		AS "OZELLIK_1_KOD",
IA1.DESCRIPTION																				AS "OZELLIK_1_AD",
IA2.ITEM_ATTRIBUTE_CODE																		AS "OZELLIK_2_KOD",
IA2.DESCRIPTION																				AS "OZELLIK_2_AD",
IA3.ITEM_ATTRIBUTE_CODE																		AS "OZELLIK_3_KOD",
IA3.DESCRIPTION																				AS "OZELLIK_3_AD",
LOT.LOT_CODE																				AS "PARTI_KOD",
LOT.DESCRIPTION																				AS "PARTI_AD",
QLT.QUALITY_CODE																			AS "KALITE_KOD",
QLT.DESCRIPTION																				AS "KALITE_AD",
CLR.COLOR_CODE																				AS "RENK_KOD",
CLR.DESCRIPTION																				AS "RENK_AD",
IPT.PACKAGE_TYPE_CODE																		AS "AMBALAJ_TIP_KOD",
IPT.DESCRIPTION																				AS "AMBALAJ_TIP_AD",
-----------------------------------KAYNAK BİLGİLERİ------------------------------------------------------
OFM.DOC_NO                                                                                  AS "D_TEKLIF_NO",
coalesce(RQ1.DOC_NO,RQ2.DOC_NO)                                                             AS "D_TALEP_NO",
ORD.DELIVERY_DATE                                                                           AS "D_TESLIM_TARIHI",
ORD.SHIPPING_DATE                                                                           AS "D_SEVK_TARIHI",
US1.US_NAME                                                                                 AS "SON_DEGISTIREN_AD",
US1.US_SURNAME                                                                              AS "SON_DEGISTIREN_SOYAD",
US2.US_NAME                                                                                 AS "EKLEYEN_AD",
US2.US_SURNAME                                                                              AS "EKLEYEN_SOYAD",
----------------------------------STOK RESIM--------------------------------------------------------------
ITE.IMAGE1                                                                                  AS "STOK_RESIM",
----------------------------------DEPO MIKTARI-------------------------------------------------------------
ofm.doc_no                                                                                  AS "TEKLIF_BELGE_NO",
TRP.TRANSPORTER_CODE                                                                        AS "NAKLIYECI_KODU",
TRP.TRANSPORTER_NAME                                                                        AS "NAKLIYECI_ADI",
----------------------------------KAYNAK SIPARIS BILGILERI-------------------------------------------------
KTM.DOC_NO																					AS "KAYNAK_SIP_NO",
KIT.DCARD_CODE																				AS "REZERVASYON_NO_ILISKI",
----------------------------------SOZLESME BILGILERI-------------------------------------------------------
FCM.FORM_CONTRACT_CODE																		AS "SOZLESME_KOD",
FCM.DESCRIPTION																				AS "SOZLESME_AD",
FCM.DOC_DATE																				AS "SOZLESME_TARIH",
----------------------------------OZEL KOD-----------------------------------------------------------------
OK1.CAT_CODE																				AS "OZEL_KOD_1",
OK1.DESCRIPTION																				AS "OZEL_KOD_1_AD",
OK2.CAT_CODE																				AS "OZEL_KOD_2",
OK2.DESCRIPTION																				AS "OZEL_KOD_2_AD",
ORM.ENTITY_ORDER_NO                                                                         AS "MUSTERI_SIP_NO",
----------------------------------MASTER OZEL KOD-----------------------------------------------------------------
OK3.CAT_CODE																				AS "M_OZEL_KOD_1",
OK3.DESCRIPTION																				AS "M_OZEL_KOD_1_AD",
OK4.CAT_CODE																				AS "M_OZEL_KOD_2",
OK4.DESCRIPTION																				AS "M_OZEL_KOD_2_AD",
------ANT TEKNİK
ORM.ZZ_NOTE AS SIP_ACIKLAMA,
----------KATEGORILER--------------------
C01.CATEGORIES_CODE   	   AS KATEGORI_KOD_01,
C02.CATEGORIES_CODE   	   AS KATEGORI_KOD_02,
C03.CATEGORIES_CODE   	   AS KATEGORI_KOD_03,
C04.CATEGORIES_CODE   	   AS KATEGORI_KOD_04,
C05.CATEGORIES_CODE   	   AS KATEGORI_KOD_05,
C06.CATEGORIES_CODE   	   AS KATEGORI_KOD_06,
C07.CATEGORIES_CODE   	   AS KATEGORI_KOD_07,
C08.CATEGORIES_CODE   	   AS KATEGORI_KOD_08,
C09.CATEGORIES_CODE   	   AS KATEGORI_KOD_09,
C10.CATEGORIES_CODE   	   AS KATEGORI_KOD_10,
C11.CATEGORIES_CODE   	   AS KATEGORI_KOD_11,
C12.CATEGORIES_CODE   	   AS KATEGORI_KOD_12,
C13.CATEGORIES_CODE   	   AS KATEGORI_KOD_13,
C14.CATEGORIES_CODE   	   AS KATEGORI_KOD_14,
C15.CATEGORIES_CODE   	   AS KATEGORI_KOD_15,
C16.CATEGORIES_CODE   	   AS KATEGORI_KOD_16,
C17.CATEGORIES_CODE   	   AS KATEGORI_KOD_17,
C18.CATEGORIES_CODE   	   AS KATEGORI_KOD_18,
C19.CATEGORIES_CODE   	   AS KATEGORI_KOD_19,
C20.CATEGORIES_CODE   	   AS KATEGORI_KOD_20,
C01.DESCRIPTION       	   AS KATEGORI_AD_01,
C02.DESCRIPTION       	   AS KATEGORI_AD_02,
C03.DESCRIPTION       	   AS KATEGORI_AD_03,
C04.DESCRIPTION       	   AS KATEGORI_AD_04,
C05.DESCRIPTION       	   AS KATEGORI_AD_05,
C06.DESCRIPTION       	   AS KATEGORI_AD_06,
C07.DESCRIPTION       	   AS KATEGORI_AD_07,
C08.DESCRIPTION       	   AS KATEGORI_AD_08,
C09.DESCRIPTION       	   AS KATEGORI_AD_09,
C10.DESCRIPTION       	   AS KATEGORI_AD_10,
C11.DESCRIPTION       	   AS KATEGORI_AD_11,
C12.DESCRIPTION       	   AS KATEGORI_AD_12,
C13.DESCRIPTION       	   AS KATEGORI_AD_13,
C14.DESCRIPTION       	   AS KATEGORI_AD_14,
C15.DESCRIPTION       	   AS KATEGORI_AD_15,
C16.DESCRIPTION       	   AS KATEGORI_AD_16,
C17.DESCRIPTION       	   AS KATEGORI_AD_17,
C18.DESCRIPTION       	   AS KATEGORI_AD_18,
C19.DESCRIPTION       	   AS KATEGORI_AD_19,
C20.DESCRIPTION       	   AS KATEGORI_AD_20,
'' AS ETA,
SPM.sales_person_codE 	AS SATC,
REZ.REZERV_NO 			AS R_REZERV_NO ,
REZ.SATINALMASIP_ID	 	AS R_SATINALMASIP_ID,
REZ.SATINALA_NO 		AS R_SATINALA_NO,
REZ.SATISSIP_ID 		AS R_SATISSIP_ID,
REZ.SATIS_NO 			AS R_SATIS_NO,
REZ.SATIS_D_ID 			AS R_SATIS_D_ID,
REZ.REZERV_MIKTAR 		AS R_REZERV_MIKTAR,
DP.QTY_PRM 				AS SIP_DEPO_MIKTAR,
rw.description as rez_depo,
SOURCE.*,
ord.zz_assayid as assayid,
ord.zz_kotasyonno as kotasyonno,
met.note2 as vade_vade ,
TRAL.description nakliye_ing,
TESL.description	teslim_ing,
METL.description	odeme_ing,
'WS3-' || '' || A.RESERVE_M_ID HM_REZNO,
REZ2.REZ_MIKTARI "REZ2_REZERV_MİKTARI",
ORM.zz_offersubject ,
REZ3.QTY_RESERVED REZ3_SIP_REZERV,
REZ3.REZNO REZ3_SIP_REZERV_NO,
rez3.rez_tarihi as rez3_rez_tarihi,
----------------------------------BAGLI BELGELER (tek satırda, ' - ' ile birleşik)-------------------------
OOO.belge_no AS belge_no,
OOO.miktar AS miktar,
OOO.belge_tarihi AS belge_tarihi,
RAF.RAFLAR ,
OOO.KONSDATE,
OOO.ZZ_RELADET_D_ID

FROM       filtered_orders        FOD
INNER JOIN PSMT_ORDER_D          ORD ON ORD.ORDER_D_ID = FOD.ORDER_D_ID
------------------------MASTER BAĞLANTISI---------------------------------------------
INNER JOIN PSMT_ORDER_M          ORM ON ORD.ORDER_M_ID          = ORM.ORDER_M_ID
------------------------FIRMA VE İŞYERİ BAĞLANTILARI----------------------------------
INNER JOIN GNLD_COMPANY          CMP ON ORM.CO_ID               = CMP.CO_ID
INNER JOIN GNLD_BRANCH           BRA ON ORM.BRANCH_ID           = BRA.BRANCH_ID
LEFT  JOIN FIND_TAX_OFFICE       CTX ON CMP.TAX_OFFICE_ID       = CTX.TAX_OFFICE_ID
LEFT  JOIN GNLD_COUNTRY          CUL ON CMP.COUNTRY_ID          = CUL.COUNTRY_ID
LEFT  JOIN GNLD_CITY             CSH ON CMP.CITY_ID             = CSH.CITY_ID
LEFT  JOIN GNLD_TOWN             CIL ON CMP.TOWN_ID             = CIL.TOWN_ID
INNER JOIN GNLD_CURRENCY         YPB ON CMP.CUR_ID              = YPB.CUR_ID
-----------------------MASTER BAĞLANTILARI--------------------------------------------
INNER JOIN FIND_ENTITY           ENT ON ORM.ENTITY_ID           = ENT.ENTITY_ID
LEFT  JOIN FIND_ENTITY_LANG      ENL ON ENT.ENTITY_ID           = ENL.ENTITY_ID AND ENL.LANG_ID = pLangId
LEFT  JOIN FIND_ENTITY           ENT2 ON ENT2.ENTITY_ID         = ORM.SHIPPING_ENTITY_ID
LEFT  JOIN GNLD_CITY             ESH ON ENT.CITY_ID             = ESH.CITY_ID
LEFT  JOIN GNLD_TOWN             EIL ON ENT.TOWN_ID             = EIL.TOWN_ID
LEFT  JOIN GNLD_COUNTRY          EUL ON ENT.COUNTRY_ID          = EUL.COUNTRY_ID
LEFT  JOIN FIND_TAX_OFFICE       ETX ON ENT.TAX_OFFICE_ID       = ETX.TAX_OFFICE_ID
INNER JOIN GNLD_DOC_TRA          GDT ON ORM.DOC_TRA_ID          = GDT.DOC_TRA_ID
LEFT  JOIN FIND_PAYMENT_PLAN     PLA ON ORM.PAYMENT_PLAN_M_ID   = PLA.PAYMENT_PLAN_ID
LEFT  JOIN GNLD_CURRENCY         HPM ON ORM.CUR_TRA_ID          = HPM.CUR_ID
LEFT  JOIN FIND_SALES_PERSON     SPM ON ORD.SALES_PERSON_ID     = SPM.SALES_PERSON_ID
LEFT  JOIN GNLD_CONTACT          STM ON SPM.CONTACT_ID          = STM.CONTACT_ID
LEFT  JOIN PSMD_TRANSPORTER      TRP ON TRP.TRANSPORTER_ID      = ORM.TRANSPORTER_ID
LEFT  JOIN PSMD_TRANSPORT_TYPE   TRA ON ORM.TRANSPORT_TYPE_ID   = TRA.TRANSPORT_TYPE_ID
LEFT  JOIN PSMD_TRANSPORT_TYPE_LANG TRAL ON TRAL.transport_type_id = TRA.transport_type_id AND TRAL.lang_id = 66
LEFT  JOIN PSMD_TRANSPORTER      PTA ON ORM.TRANSPORTER_ID      = PTA.TRANSPORTER_ID
LEFT  JOIN FTMD_INCOTERMS        TES ON ORM.INCOTERMS_ID        = TES.INCOTERMS_ID
LEFT  JOIN ftmd_incoterms_lang   TESL ON TESL.INCOTERMS_ID      = TES.INCOTERMS_ID AND TESL.lang_id = 66
LEFT  JOIN FTMD_PAYMENT_METHOD   MET ON ORM.PAYMENT_METHOD_ID   = MET.PAYMENT_METHOD_ID
LEFT  JOIN FTMD_PAYMENT_METHOD_LANG METL ON METL.PAYMENT_METHOD_ID = MET.PAYMENT_METHOD_ID AND METL.lang_id = 66
LEFT  JOIN GNLD_COUNTRY          OUL ON ORM.SHIPPING_COUNTRY_ID = OUL.COUNTRY_ID
LEFT  JOIN GNLD_CITY             OSH ON ORM.SHIPPING_CITY_ID    = OSH.CITY_ID
LEFT  JOIN GNLD_TOWN             OIL ON ORM.SHIPPING_TOWN_ID    = OIL.TOWN_ID
LEFT  JOIN FIND_BANK_ACC         FBA ON ORM.ISSUING_BANK_ID     = FBA.BANK_ACC_ID
LEFT  JOIN GNLD_CURRENCY         FBC ON FBA.CUR_TRA_ID          = FBC.CUR_ID
LEFT  JOIN FIND_BANK_ACC         MBK ON ORM.ADVISING_BANK_ID    = MBK.BANK_ACC_ID
LEFT  JOIN GNLD_CURRENCY         MBC ON MBK.CUR_TRA_ID          = MBC.CUR_ID
----------------------DETAY BAĞLANTILARI----------------------------------------------
LEFT  JOIN INVD_WHOUSE           WHO ON ORD.WHOUSE_ID           = WHO.WHOUSE_ID
INNER JOIN INVW_ITEM_TABLES      IIT ON ORD.DCARD_ID            = IIT.DCARD_ID AND ORD.LINE_TYPE = IIT.LINETYPE
LEFT  JOIN INVW_ITEM_TABLES_LANG IIL ON IIT.DCARD_ID            = IIL.DCARD_ID AND IIT.LINETYPE = IIL.LINETYPE AND IIL.cultureid = pLangId
LEFT  JOIN INVD_ITEM             ITE ON ORD.DCARD_ID            = ITE.ITEM_ID
LEFT  JOIN INVD_ITEM_LANG        ITL ON ITE.ITEM_ID             = ITL.ITEM_ID AND ORD.LINE_TYPE = 1 AND ITL.LANG_ID = pLangId
LEFT  JOIN INVD_UNIT             SBR ON ITE.UNIT_ID             = SBR.UNIT_ID
LEFT  JOIN INVD_UNIT_LANG        SBL ON SBR.UNIT_ID             = SBL.UNIT_ID AND SBL.LANG_ID = pLangId
LEFT  JOIN INVD_UNIT             HBR ON ORD.UNIT_ID             = HBR.UNIT_ID
LEFT  JOIN INVD_UNIT_LANG        HBL ON HBR.UNIT_ID             = HBL.UNIT_ID AND HBL.LANG_ID = pLangId
LEFT  JOIN INVD_UNIT			 UN2 ON ORD.UNIT2_ID            = UN2.UNIT_ID
LEFT  JOIN GNLD_CURRENCY         HPD ON ORD.CUR_TRA_ID          = HPD.CUR_ID
LEFT  JOIN FIND_COST_CENTER      FCC ON ORD.COST_CENTER_ID      = FCC.COST_CENTER_ID
LEFT  JOIN FIND_COST_CENTER_LANG FCL ON FCC.COST_CENTER_ID      = FCL.COST_CENTER_ID AND FCL.LANG_ID = pLangId
LEFT  JOIN FIND_ANALYSIS         ANA ON ORD.ANALYSIS_ID         = ANA.ANALYSIS_ID
LEFT  JOIN FIND_ANALYSIS_LANG    ANL ON ANA.ANALYSIS_ID         = ANL.ANALYSIS_ID AND ANL.LANG_ID = pLangId
LEFT  JOIN FIND_PROJECT_M		 FPM ON ORD.PROJECT_M_ID		= FPM.PROJECT_M_ID
LEFT  JOIN FINT_FORM_CONTRACT_M  FCM ON ORD.FORM_CONTRACT_M_ID  = FCM.FORM_CONTRACT_M_ID
----------------------KAYNAK BAĞLANTILARI--------------------------------------------
LEFT JOIN PSMT_OFFER_D           OFD ON OFD.OFFER_D_ID          = ORD.SOURCE_D_ID  AND ORD.SOURCE_APP IN (101,121)
LEFT JOIN PSMT_OFFER_M           OFM ON OFD.OFFER_M_ID          = OFM.OFFER_M_ID
LEFT JOIN PSMT_REQUEST_D         RQ1 ON ORD.SOURCE_D_ID         = RQ1.REQUEST_D_ID AND ORD.SOURCE_APP = 100
LEFT JOIN PSMT_REQUEST_D         RQ2 ON OFD.SOURCE_D_ID         = RQ2.REQUEST_D_ID AND OFD.SOURCE_APP = 100
LEFT JOIN USERS                  US1 ON US1.US_ID               = ORM.UPDATE_USER_ID
LEFT JOIN USERS                  US2 ON US2.US_ID               = ORM.CREATE_USER_ID
LEFT JOIN zzmw_location          RAF ON RAF.ITEM_ID             = ORD.ITEM_ID
------
LEFT JOIN (
            SELECT
            'WS3-'||''||RM.ORDER_RESERVE_DETAIL_M_ID rezerv_no  ,
            ORM.order_m_id SATINALMASIP_ID,
            ORM.doc_no SATINALA_NO,
            OM.order_m_id SATISSIP_ID,
            OM.doc_no SATIS_NO,
            OD.order_d_id SATIS_D_ID,
            RM.qty REZERV_MIKTAR
            FROM PSMT_ORDER_RESERVE_DETAIL_M RM
            LEFT JOIN PSMT_ORDER_RESERVE_DETAIL_D RD ON RD.order_reserve_detail_m_id = RM.order_reserve_detail_m_id
            LEFT JOIN PSMT_ORDER_M  ORM ON ORM.ORDER_M_ID = RM.ORDER_M_ID
            LEFT JOIN PSMT_ORDER_D OD ON OD.ORDER_D_ID = RD.ORDER_D_ID
            LEFT JOIN PSMT_ORDER_M OM ON OM.ORDER_M_ID = OD.ORDER_M_ID
) REZ ON REZ.SATIS_D_ID = ORD.ORDER_D_ID

LEFT JOIN
(--SİPARİŞE AİT REZERVLERİ BULUYOR:
SELECT
    REZ.ITEM_ID,
    REZ.WHOUSE_ID,
    E.WHOUSE_CODE AS REZ_DEPO,
    SUM(REZ.QTY_REMAIN_PRM) AS REZ_MIKTARI
FROM INVT_RESERVE_M REZ
LEFT JOIN INVD_WHOUSE E
    ON E.WHOUSE_ID = REZ.WHOUSE_ID
WHERE REZ.OPEN_CLOSE = 1
GROUP BY
    REZ.ITEM_ID,
    REZ.WHOUSE_ID,
    E.WHOUSE_CODE
) REZ2 ON REZ2.item_id = ord.item_id
      AND rez2.whouse_id = ord.whouse_id

LEFT JOIN (
          SELECT
          I.ITEM_CODE,
          W.whouse_code,
          W.whouse_id,
          BW.item_id,
          BW.qty_prm,
          bw.co_id
          FROM INVD_BWH_ITEM BW
          LEFT JOIN invd_whouse W ON W.whouse_id = BW.whouse_id
          LEFT JOIN INVD_ITEM I ON I.ITEM_ID = BW.item_id
) DP ON DP.whouse_id = ORD.whouse_id
    AND DP.ITEM_ID = ORD.ITEM_ID
    AND dp.co_id = orm.co_id

LEFT JOIN (
SELECT
D.ORDER_D_ID,
SM.DOC_NO KAYNAKBELGENO,
SD.LINE_NO KAYNAKSATIRNO
FROM PSMT_ORDER_D D
LEFT JOIN PSMT_ORDER_D SD ON SD.ORDER_D_ID = D.SOURCE_D_ID
LEFT JOIN PSMT_ORDER_M SM ON SD.ORDER_M_ID = SM.ORDER_M_ID
) SOURCE ON SOURCE.ORDER_D_ID = ORD.ORDER_D_ID

LEFT JOIN (
SELECT
RM.ORDER_D_ID,
RM.reserve_m_id,
RM.QTY_RESERVED,
'WS3-'||''||RM.RESERVE_M_ID AS REZNO,
rm.create_date as rez_tarihi
FROM INVT_RESERVE_M RM
WHERE rm.OPEN_CLOSE = 1
) REZ3 ON REZ3.ORDER_D_ID = ORD.ORDER_D_ID

-----
LEFT JOIN  INVT_RESERVE_M A ON A.ORDER_D_ID = ORD.ORDER_D_ID AND a.OPEN_CLOSE = 1
LEFT JOIN  invd_whouse rw   ON a.whouse_id  = rw.whouse_id

----------------------STOK OZELLIK---------------------------------------------------
LEFT JOIN INVD_ITEM_ATTRIBUTE    IA1 ON ORD.ITEM_ATTRIBUTE1_ID  = IA1.ITEM_ATTRIBUTE_ID
LEFT JOIN INVD_ITEM_ATTRIBUTE    IA2 ON ORD.ITEM_ATTRIBUTE2_ID  = IA2.ITEM_ATTRIBUTE_ID
LEFT JOIN INVD_ITEM_ATTRIBUTE    IA3 ON ORD.ITEM_ATTRIBUTE3_ID  = IA3.ITEM_ATTRIBUTE_ID
LEFT JOIN INVD_LOT				 LOT ON ORD.LOT_ID              = LOT.LOT_ID
LEFT JOIN INVD_QUALITY           QLT ON ORD.QUALITY_ID          = QLT.QUALITY_ID
LEFT JOIN INVD_PACKAGE_TYPE      IPT ON ORD.PACKAGE_TYPE_ID     = IPT.PACKAGE_TYPE_ID
LEFT JOIN INVD_COLOR             CLR ON ORD.COLOR_ID            = CLR.COLOR_ID
--------------------- CAPRAZ STOK ---------------------------------------------------
LEFT JOIN INVT_CROSS_REF_M       RFM ON ENT.ENTITY_ID           = RFM.ENTITY_ID
LEFT JOIN INVT_CROSS_REF_D       RFD ON RFM.CROSS_REF_M_ID      = RFD.CROSS_REF_M_ID AND ORD.ITEM_ID = RFD.ITEM_ID AND ORD.ENTITY_ITEM_ID = RFD.CROSS_REF_D_ID
----------------OZEL KOD FILTRELERI----------------------------------------------
LEFT JOIN GNLD_CATEGORY          OK1 ON ORD.CAT_CODE1_ID        = OK1.CAT_CODE_ID
LEFT JOIN GNLD_CATEGORY          OK2 ON ORD.CAT_CODE2_ID        = OK2.CAT_CODE_ID
----------------MASTER OZEL KOD FILTRELERI----------------------------------------------
LEFT JOIN GNLD_CATEGORY          OK3 ON ORM.CAT_CODE1_ID        = OK3.CAT_CODE_ID
LEFT JOIN GNLD_CATEGORY          OK4 ON ORM.CAT_CODE2_ID        = OK4.CAT_CODE_ID
----------------KAYNAK_SATIS_SIPARIS---------------------------------------------
LEFT JOIN PSMT_ORDER_D           KTD ON ORD.SOURCE_ORDER_D_ID   = KTD.ORDER_D_ID
LEFT JOIN PSMT_ORDER_M			 KTM ON ORD.SOURCE_ORDER_M_ID	= KTM.ORDER_M_ID
LEFT JOIN INVW_ITEM_TABLES       KIT ON KTD.DCARD_ID			= KIT.DCARD_ID AND KTD.LINE_TYPE = KIT.LINETYPE
----------------------KATEGORI BAGLANTILARI------------------------------------------
LEFT  JOIN GNLD_CATEGORIES       C01 ON ITE.CATEGORIES1_ID  = C01.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C02 ON ITE.CATEGORIES2_ID  = C02.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C03 ON ITE.CATEGORIES3_ID  = C03.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C04 ON ITE.CATEGORIES4_ID  = C04.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C05 ON ITE.CATEGORIES5_ID  = C05.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C06 ON ITE.CATEGORIES6_ID  = C06.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C07 ON ITE.CATEGORIES7_ID  = C07.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C08 ON ITE.CATEGORIES8_ID  = C08.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C09 ON ITE.CATEGORIES9_ID  = C09.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C10 ON ITE.CATEGORIES10_ID = C10.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C11 ON ITE.CATEGORIES11_ID = C11.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C12 ON ITE.CATEGORIES12_ID = C12.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C13 ON ITE.CATEGORIES13_ID = C13.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C14 ON ITE.CATEGORIES14_ID = C14.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C15 ON ITE.CATEGORIES15_ID = C15.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C16 ON ITE.CATEGORIES16_ID = C16.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C17 ON ITE.CATEGORIES17_ID = C17.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C18 ON ITE.CATEGORIES18_ID = C18.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C19 ON ITE.CATEGORIES19_ID = C19.CATEGORIES_ID
LEFT  JOIN GNLD_CATEGORIES       C20 ON ITE.CATEGORIES20_ID = C20.CATEGORIES_ID
----------------------BAGLI BELGELER--------------------------------------------------
-- Sipariş satırı başına TEK satır döner; belge numaraları ' - ' ile yan yana birleşir.
-- GROUP BY sadece ZZ_RELADET_D_ID: konsdate gruplamaya girmediği için satır çoklamaz.
LEFT JOIN (
    SELECT
        D.ZZ_RELADET_D_ID,
        STRING_AGG(DISTINCT M.DOC_NO, ' - ' ORDER BY M.DOC_NO) AS BELGE_NO,
        SUM(D.QTY)                                             AS MIKTAR,
        MIN(M.DOC_DATE)                                        AS BELGE_TARIHI,
        MIN(SS.konsdate)                                       AS KONSDATE
    FROM PSMT_ORDER_D D
    LEFT JOIN PSMT_ORDER_M M ON M.ORDER_M_ID = D.ORDER_M_ID
    LEFT JOIN (
        SELECT kaynak_sasdid, MIN(konsdate) AS konsdate
        FROM zzmw_shipment_source
        GROUP BY kaynak_sasdid
    ) SS ON SS.kaynak_sasdid = D.ORDER_D_ID
    WHERE D.ZZ_RELADET_D_ID IS NOT NULL
    GROUP BY D.ZZ_RELADET_D_ID
) OOO ON OOO.ZZ_RELADET_D_ID = ORD.ORDER_D_ID

WHERE TRUE
ORDER BY CMP.CO_CODE,BRA.BRANCH_CODE,ORM.DOC_DATE,ORD.LINE_NO;
-----------------------------------------------------------------------------------------------------------------------------
END;
$body$;
