SELECT
    ------------------- BELGE MASTER BILGILERI -------------------

    PID.ORDER_D_ID,
    PIM.DOC_NO AS SIPARIS_NO,
    PIM.ORDER_M_ID AS ORDER_M_ID,
    PIM.DOC_DATE AS SIPARIS_TARIH,
    EXTRACT(MONTH FROM PIM.DOC_DATE) AS "AY",
    PIM.DUE_DAY AS SIPARISIN_VADESI,
    GDT.DOC_TRA_CODE AS HAREKET_KOD,
    GDT.DESCRIPTION AS HAREKET_AD,

    CASE PIM.PURCHASE_SALES
        WHEN 1 THEN 'Alis'
        WHEN 2 THEN 'Satis'
        WHEN 3 THEN 'Satis_Iade'
        WHEN 4 THEN 'Alis_Iade'
    END AS ALIS_SATIS,

    FFT.ENTITY_CODE AS MUSTERI_KODU,
    FFT.ENTITY_NAME AS MUSTERI_ADI,
    NVL(FFT.TAX_NO, '') AS CARI_VERGI_NO,
    NVL(FFT.IDENTIFY_NO, '') AS CARI_TC_NO,
    FSP.SALES_PERSON_CODE AS SATICI_KOD,
    PIM.ENTITY_ORDER_NO AS MUSTERI_SIPARIS_NO,

    ------------------- BELGE DETAY BILGILERI -------------------

    PID.LINE_NO AS SIRA_NO,

    CASE PID.LINE_TYPE
        WHEN 1 THEN 'S'
        WHEN 2 THEN 'M'
        WHEN 3 THEN 'H'
    END AS SATIR_TIP,

    IIT.DCARD_CODE AS URUN_KODU,
    IIT.DCARD_NAME AS URUN_TANIM,
    PID.ITEM_NAME_MANUAL AS STOK_HIZMET_AD_GIRILEN,
    HBR.UNIT_CODE AS BIRIM_CINSI,
    WHO.WHOUSE_CODE AS DEPO_KOD,
    PID.ENTITY_ORDER_NO AS D_MUSTERI_SIPARIS_NO,
    PID.NOTE2 AS SATIR_ACIKLAMASI,
    PID.VAT_RATE AS ORAN_KDV,

    CASE PID.ORDER_STATUS
        WHEN 1 THEN 'ACIK'
        WHEN 2 THEN 'KAPALI'
    END AS D_SIPARIS_DURUM,

    ------------------- BELGE MIKTAR BILGILERI -------------------

    PID.QTY AS MIKTAR,
    PID.QTY_SHIPPING AS SEVK_EDILEN_MIKTAR,
    PID.QTY - PID.QTY_SHIPPING AS SEVKIYAT_SONRASI_KALAN,

    ------------------- BELGE TUTAR BILGILERI -------------------

    HPR.CUR_CODE AS PARA_BIRIM,
    PID.AMT_TRA AS TOPLAM_FIYAT,
    PID.AMT AS TUTAR_TL,
    ROUND((PID.AMT_VAT / PID.CUR_RATE_TRA), 2) AS TUTAR_KDV,
    PID.UNIT_PRICE_TRA AS BIRIM_FIYAT,

    CASE
        WHEN HPR.CUR_CODE = 'USD' THEN
            ROUND(
                COALESCE(PID.UNIT_PRICE_TRA, 0)::numeric,
                4
            )::numeric(18,4)
        ELSE
            ROUND(
                COALESCE(
                    PID.UNIT_PRICE / NULLIF(USDCRQNB.CUR_RATE_TRA, 0),
                    0
                )::numeric,
                4
            )::numeric(18,4)
    END AS BIRIM_USD_QNB_SATIS,

    CASE
        WHEN HPR.CUR_CODE = 'USD' THEN
            ROUND(
                COALESCE(PID.AMT_TRA, 0)::numeric,
                2
            )::numeric(18,2)
        ELSE
            ROUND(
                COALESCE(
                    (PID.UNIT_PRICE * PID.QTY)
                    / NULLIF(USDCRQNB.CUR_RATE_TRA, 0),
                    0
                )::numeric,
                2
            )::numeric(18,2)
    END AS TOPLAM_USD_QNB_SATIS,

    STSREZ.*,

    SEVK.idoc_no AS IRSALIYE_NO,
    SEVK.idoc_date AS IRS_TRH,
    COALESCE(SEVK.fdoc_no, PIM.gnl_note5) AS FATURA_NO,
    SEVK.durum AS FATURA_DURUMU,
    SEVK.fdoc_date AS FATURA_TARIH,

    OOO.belge_no AS SATINALMA_SIP_NO,
    OOO.miktar AS SATINALMA_MIKTAR,
    OOO.belge_tarihi AS SATINALMA_SIP_TRH,

    C01.DESCRIPTION AS URUN_TEDARIKCISI,
    C02.DESCRIPTION AS URUN_TIPI,
    C03.DESCRIPTION AS MARKA,
    C04.DESCRIPTION AS HEDEF_KODU,
    C05.DESCRIPTION AS BUSINESS_UNIT,

    D1.QTY1 AS ADANA_TAKİP_MİKTAR,
    D1.QTY2 AS ADANA_SERBEST_MİKTAR,
    D2.QTY1 AS ANKARA_TAKİP_MİKTAR,
    D2.QTY2 AS ANKARA_SERBEST_MİKTAR,
    D3.QTY1 AS İZMİR_TAKİP_MİKTAR,
    D3.QTY2 AS İZMİR_SERBEST_MİKTAR,
    D4.QTY1 AS MERKEZ_TAKİP_MİKTAR,
    D4.QTY2 AS MERKEZ_KULLANILABILIR,

    G01.DESCRIPTION AS BÖLGE,
    G02.DESCRIPTION AS SEKTÖR,
    FFT.ADD_STRING01 AS UYARI,
    PIM.ZZ_NOTE AS SİPARİS_GENEL_AÇIKLAMASI,
    OOO.konsdate AS KONSIMENTO_TARIHI,
    OOO.BELGE_NO AS YUKLEME_NO

FROM PSMT_ORDER_D PID

------------------- MASTER BAGLANTI -------------------

INNER JOIN PSMT_ORDER_M PIM
    ON PID.ORDER_M_ID = PIM.ORDER_M_ID

------------------- FIRMA ISYERI -------------------

INNER JOIN GNLD_COMPANY CMP
    ON PID.CO_ID = CMP.CO_ID

INNER JOIN GNLD_BRANCH BRA
    ON PID.BRANCH_ID = BRA.BRANCH_ID

------------------- HAREKET KOD BAGLANTISI -------------------

INNER JOIN GNLD_DOC_TRA GDT
    ON PIM.DOC_TRA_ID = GDT.DOC_TRA_ID

------------------- CARI KARTLARI -------------------

INNER JOIN FIND_ENTITY FFT
    ON PIM.ENTITY_ID = FFT.ENTITY_ID

------------------- STOK HIZMET MUHASEBE KARTLARI -------------------

LEFT JOIN INVW_ITEM_TABLES IIT
    ON PID.DCARD_ID = IIT.DCARD_ID
   AND PID.LINE_TYPE = IIT.LINETYPE

------------------- DEPO BAGLANTISI -------------------

LEFT JOIN INVD_WHOUSE WHO
    ON PID.WHOUSE_ID = WHO.WHOUSE_ID

------------------- STOK KART BAGLANTISI -------------------

LEFT JOIN INVD_ITEM ITE
    ON PID.DCARD_ID = ITE.ITEM_ID
   AND PID.LINE_TYPE = 1

LEFT JOIN INVD_UNIT STB
    ON ITE.UNIT_ID = STB.UNIT_ID

------------------- HAREKET BIRIM BILGILERI -------------------

LEFT JOIN INVD_UNIT HBR
    ON PID.UNIT_ID = HBR.UNIT_ID

------------------- PARA BIRIMI BAGLANTILARI -------------------

LEFT JOIN GNLD_CURRENCY HPR
    ON PID.CUR_TRA_ID = HPR.CUR_ID

LEFT JOIN GNLD_CURRENCY YPR
    ON CMP.CUR_ID = YPR.CUR_ID

------------------- SATICI KOD BAGLANTISI -------------------

LEFT JOIN FIND_SALES_PERSON FSP
    ON PID.SALES_PERSON_ID = FSP.SALES_PERSON_ID

LEFT JOIN GNLD_CONTACT CON
    ON FSP.CONTACT_ID = CON.CONTACT_ID

------------------- SATINALMA SIPARISI -------------------
-- Sipariş satırı başına TEK satır döner; belge numaraları ' - ' ile yan yana birleşir.
-- GROUP BY sadece ZZ_RELADET_D_ID: DOC_NO gruplamaya girmediği için satır çoklamaz.

LEFT JOIN
(
    SELECT
        D.ZZ_RELADET_D_ID,
        STRING_AGG(DISTINCT M.DOC_NO, ' - ' ORDER BY M.DOC_NO) AS BELGE_NO,
        SUM(D.QTY) AS MIKTAR,
        MIN(M.DOC_DATE) AS BELGE_TARIHI,
        MIN(SS.konsdate) AS konsdate
    FROM PSMT_ORDER_D D

    LEFT JOIN PSMT_ORDER_M M
        ON M.ORDER_M_ID = D.ORDER_M_ID

    LEFT JOIN
    (
        SELECT
            kaynak_sasdid,
            MIN(konsdate) AS konsdate
        FROM zzmw_shipment_source
        GROUP BY kaynak_sasdid
    ) SS
        ON SS.kaynak_sasdid = D.ORDER_D_ID

    WHERE D.ZZ_RELADET_D_ID IS NOT NULL

    GROUP BY
        D.ZZ_RELADET_D_ID
) OOO
    ON OOO.ZZ_RELADET_D_ID = PID.ORDER_D_ID

------------------- QNB SATIS - DOLAR -------------------

LEFT JOIN
(
    SELECT
        CR.DOC_DATE,
        CR.CUR_RATE_TRA
    FROM GNLD_DAILY_CUR_RATE CR
    WHERE CR.CUR_RATE_TYPE_ID = 278
      AND CR.CUR_FROM_ID = 116
) USDCRQNB
    ON USDCRQNB.DOC_DATE =
    (
        CASE '@DocDateL@'
            WHEN CHR(64) || 'DocDateL' || CHR(64)
                THEN TO_DATE('31.12.9999', 'DD.MM.YYYY')
            WHEN 'null'
                THEN TO_DATE('31.12.9999', 'DD.MM.YYYY')
            ELSE TO_DATE('@DocDateL@', 'DD.MM.YYYY')
        END
    )

------------------- CARI KATEGORI KOD BAGLANTISI -------------------

LEFT JOIN GNLD_CATEGORIES G01
    ON FFT.CATEGORIES1_ID = G01.CATEGORIES_ID

LEFT JOIN GNLD_CATEGORIES G02
    ON FFT.CATEGORIES2_ID = G02.CATEGORIES_ID

------------------- STOK KATEGORI KOD BAGLANTISI -------------------

LEFT JOIN GNLD_CATEGORIES C01
    ON ITE.CATEGORIES1_ID = C01.CATEGORIES_ID

LEFT JOIN GNLD_CATEGORIES C02
    ON ITE.CATEGORIES2_ID = C02.CATEGORIES_ID

LEFT JOIN GNLD_CATEGORIES C03
    ON ITE.CATEGORIES3_ID = C03.CATEGORIES_ID

LEFT JOIN GNLD_CATEGORIES C04
    ON ITE.CATEGORIES4_ID = C04.CATEGORIES_ID

LEFT JOIN GNLD_CATEGORIES C05
    ON ITE.CATEGORIES5_ID = C05.CATEGORIES_ID

------------------- DEPO VE REZERV MIKTARLARI -------------------

LEFT JOIN
(
    SELECT
        IT.QTY_PRM - COALESCE(RS.SUM_RESERVE, 0) AS QTY2,
        IT.QTY_PRM AS QTY1,
        IT.ITEM_ID
    FROM INVD_BWH_ITEM IT
    LEFT JOIN INVW_SUM_RESERVE RS
        ON IT.WHOUSE_ID = RS.WHOUSE_ID
       AND IT.ITEM_ID = RS.ITEM_ID
    WHERE IT.WHOUSE_ID = 3688
      AND IT.BRANCH_ID = 6750
) D1
    ON ITE.ITEM_ID = D1.ITEM_ID

LEFT JOIN
(
    SELECT
        IT.QTY_PRM - COALESCE(RS.SUM_RESERVE, 0) AS QTY2,
        IT.QTY_PRM AS QTY1,
        IT.ITEM_ID
    FROM INVD_BWH_ITEM IT
    LEFT JOIN INVW_SUM_RESERVE RS
        ON IT.WHOUSE_ID = RS.WHOUSE_ID
       AND IT.ITEM_ID = RS.ITEM_ID
    WHERE IT.WHOUSE_ID = 3686
      AND IT.BRANCH_ID = 6750
) D2
    ON ITE.ITEM_ID = D2.ITEM_ID

LEFT JOIN
(
    SELECT
        IT.QTY_PRM - COALESCE(RS.SUM_RESERVE, 0) AS QTY2,
        IT.QTY_PRM AS QTY1,
        IT.ITEM_ID
    FROM INVD_BWH_ITEM IT
    LEFT JOIN INVW_SUM_RESERVE RS
        ON IT.WHOUSE_ID = RS.WHOUSE_ID
       AND IT.ITEM_ID = RS.ITEM_ID
    WHERE IT.WHOUSE_ID = 3687
      AND IT.BRANCH_ID = 6750
) D3
    ON ITE.ITEM_ID = D3.ITEM_ID

LEFT JOIN
(
    SELECT
        IT.QTY_PRM - COALESCE(RS.SUM_RESERVE, 0) AS QTY2,
        IT.QTY_PRM AS QTY1,
        IT.ITEM_ID
    FROM INVD_BWH_ITEM IT
    LEFT JOIN INVW_SUM_RESERVE RS
        ON IT.WHOUSE_ID = RS.WHOUSE_ID
       AND IT.ITEM_ID = RS.ITEM_ID
    WHERE IT.WHOUSE_ID = 3102
      AND IT.BRANCH_ID = 6750
) D4
    ON ITE.ITEM_ID = D4.ITEM_ID

------------------- SIPARISE AIT REZERV BILGILERI -------------------

LEFT JOIN
(
    SELECT
        REZ.ORDER_D_ID,
        REZ.CREATE_DATE AS REZ_TARIHI,
        'WS3-' || '' || REZ.RESERVE_M_ID AS REZ_NO,
        E.WHOUSE_CODE AS REZ_DEPO,
        REZ.QTY_REMAIN_PRM AS REZ_MIKTARI
    FROM INVT_RESERVE_M REZ

    LEFT JOIN INVD_WHOUSE E
        ON E.WHOUSE_ID = REZ.WHOUSE_ID

    WHERE REZ.OPEN_CLOSE = 1
) STSREZ
    ON STSREZ.ORDER_D_ID = PID.ORDER_D_ID

------------------- SEVK -------------------

LEFT JOIN
(
    SELECT
        X.SOURCE_M_ID,
        X.SOURCE_D_ID,
        STRING_AGG(DISTINCT NULLIF(X.IDOC_NO, ''), ', ') AS IDOC_NO,
        STRING_AGG(DISTINCT NULLIF(X.IDOC_DATE, ''), ', ') AS IDOC_DATE,
        STRING_AGG(DISTINCT NULLIF(X.FDOC_NO, ''), ', ') AS FDOC_NO,
        STRING_AGG(DISTINCT NULLIF(X.FDOC_DATE, ''), ', ') AS FDOC_DATE,
        STRING_AGG(DISTINCT NULLIF(X.DURUM, ''), ', ') AS DURUM

    FROM
    (
        ------------------- IRSALIYE UZERINDEN FATURA -------------------

        SELECT
            ID.SOURCE_M_ID,
            ID.SOURCE_D_ID,
            STRING_AGG(DISTINCT IM.DOC_NO, ', ') AS IDOC_NO,
            STRING_AGG(
                DISTINCT TO_CHAR(IM.DOC_DATE, 'dd.mm.yyyy'),
                ', '
            ) AS IDOC_DATE,
            STRING_AGG(DISTINCT FM.DOC_NO, ', ') AS FDOC_NO,
            STRING_AGG(
                DISTINCT TO_CHAR(FM.DOC_DATE, 'dd.mm.yyyy'),
                ', '
            ) AS FDOC_DATE,
            '' AS DURUM

        FROM INVT_ITEM_D ID

        LEFT JOIN INVT_ITEM_M IM
            ON ID.ITEM_M_ID = IM.ITEM_M_ID

        LEFT JOIN PSMT_INVOICE_D FD
            ON ID.ITEM_D_ID = FD.SOURCE_D_ID
           AND ID.ITEM_M_ID = FD.SOURCE_M_ID

        LEFT JOIN PSMT_INVOICE_M FM
            ON FD.INVOICE_M_ID = FM.INVOICE_M_ID
           AND COALESCE(FM.E_INVOICE_STATUS, 0) NOT IN (7, 8, 98, 120)

        GROUP BY
            ID.SOURCE_M_ID,
            ID.SOURCE_D_ID

        UNION ALL

        ------------------- DIREKT FATURA -------------------

        SELECT
            FD.SOURCE_M_ID,
            FD.SOURCE_D_ID,
            NULL AS IDOC_NO,
            NULL AS IDOC_DATE,
            STRING_AGG(DISTINCT FM.DOC_NO, ', ') AS FDOC_NO,
            STRING_AGG(
                DISTINCT TO_CHAR(FM.DOC_DATE, 'dd.mm.yyyy'),
                ', '
            ) AS FDOC_DATE,
            A.ENUM_DESC AS DURUM

        FROM PSMT_INVOICE_D FD

        INNER JOIN PSMT_INVOICE_M FM
            ON FD.INVOICE_M_ID = FM.INVOICE_M_ID
           AND COALESCE(FM.E_INVOICE_STATUS, 0) NOT IN (7, 8, 98, 120)

        LEFT JOIN GNLD_ENUMS A
            ON FM.E_INVOICE_STATUS = A.ENUM_VALUE
           AND A.SOURCE_ENUM = 'EInvoiceStatus'

        GROUP BY
            FD.SOURCE_M_ID,
            FD.SOURCE_D_ID,
            A.ENUM_DESC

        UNION ALL

        ------------------- DOSYA / FATURA -------------------

        SELECT
            ED.SOURCE_M_ID,
            ED.SOURCE_D_ID,
            NULL AS IDOC_NO,
            NULL AS IDOC_DATE,
            STRING_AGG(DISTINCT EM.INVOICE_DOC_NO, ', ') AS FDOC_NO,
            STRING_AGG(
                DISTINCT TO_CHAR(EM.INVOICE_DATE, 'dd.mm.yyyy'),
                ', '
            ) AS FDOC_DATE,
            '' AS DURUM

        FROM FTMT_FILE_E_D ED

        LEFT JOIN FTMT_FILE_E_M EM
            ON ED.FILE_E_M_ID = EM.FILE_E_M_ID

        GROUP BY
            ED.SOURCE_M_ID,
            ED.SOURCE_D_ID
    ) X

    GROUP BY
        X.SOURCE_M_ID,
        X.SOURCE_D_ID
) SEVK
    ON PID.ORDER_D_ID = SEVK.SOURCE_D_ID
   AND PID.ORDER_M_ID = SEVK.SOURCE_M_ID

WHERE
    ------------------- FIRMA ISYERI FILTRESI -------------------

    (
        CMP.CO_CODE IN
        (
            SELECT CODE
            FROM RP_SPLIT('@CoCode@')
        )
        OR '@CoCode@' = 'null'
    )

AND
    (
        BRA.BRANCH_CODE IN
        (
            SELECT CODE
            FROM RP_SPLIT('@BranchCodes@')
        )
        OR '@BranchCodeS@' = 'null'
    )

------------------- HESAP FILTRELERI -------------------

AND (FFT.ENTITY_CODE >= '@EntityCodeF@' OR '@EntityCodeF@' = 'null')
AND (FFT.ENTITY_CODE <= '@EntityCodeL@' OR '@EntityCodeL@' = 'null')

------------------- HAREKET KOD FILTRESI -------------------

AND
    (
        GDT.DOC_TRA_CODE IN
        (
            SELECT CODE
            FROM RP_SPLIT('@DocTraCodes@')
        )
        OR '@DocTraCodes@' = 'null'
    )

------------------- KART FILTRELERI -------------------

AND
    (
        ('@ReportLineType@' = '1' AND PID.LINE_TYPE = 1)
        OR
        ('@ReportLineType@' = '3' AND PID.LINE_TYPE = 3)
        OR
        ('@ReportLineType@' = '0')
    )

------------------- DEPO FILTRESI -------------------

AND
    (
        WHO.WHOUSE_CODE IN
        (
            SELECT CODE
            FROM RP_SPLIT('@WhouseCodes@')
        )
        OR '@WhouseCodes@' = 'null'
    )

------------------- SIPARIS DURUM FILTRESI -------------------

AND
    (
        ('@ReportOpenClose@' = '1' AND PID.ORDER_STATUS = 1)
        OR
        ('@ReportOpenClose@' = '2' AND PID.ORDER_STATUS = 2)
        OR
        ('@ReportOpenClose@' = '0')
    )

------------------- TARIH FILTRESI -------------------

AND
    (
        TO_DATE(PIM.DOC_DATE, 'DD.MM.YYYY') >=
        (
            CASE '@DocDateF@'
                WHEN CHR(64) || 'DocDateF' || CHR(64)
                    THEN TO_DATE('01.01.0001', 'DD.MM.YYYY')
                WHEN 'null'
                    THEN TO_DATE('01.01.0001', 'DD.MM.YYYY')
                ELSE TO_DATE('@DocDateF@', 'DD.MM.YYYY')
            END
        )
    )

AND
    (
        TO_DATE(PIM.DOC_DATE, 'DD.MM.YYYY') <=
        (
            CASE '@DocDateL@'
                WHEN CHR(64) || 'DocDateL' || CHR(64)
                    THEN TO_DATE('31.12.9999', 'DD.MM.YYYY')
                WHEN 'null'
                    THEN TO_DATE('31.12.9999', 'DD.MM.YYYY')
                ELSE TO_DATE('@DocDateL@', 'DD.MM.YYYY')
            END
        )
    )

------------------- DETAY SEVK TARIHI FILTRESI -------------------

AND
    (
        TO_DATE(PID.SHIPPING_DATE, 'DD.MM.YYYY') >=
        (
            CASE '@ShippingDateF@'
                WHEN CHR(64) || 'ShippingDateF' || CHR(64)
                    THEN TO_DATE('01.01.0001', 'DD.MM.YYYY')
                WHEN 'null'
                    THEN TO_DATE('01.01.0001', 'DD.MM.YYYY')
                ELSE TO_DATE('@ShippingDateF@', 'DD.MM.YYYY')
            END
        )
    )

AND
    (
        TO_DATE(PID.SHIPPING_DATE, 'DD.MM.YYYY') <=
        (
            CASE '@ShippingDateL@'
                WHEN CHR(64) || 'ShippingDateL' || CHR(64)
                    THEN TO_DATE('31.12.9999', 'DD.MM.YYYY')
                WHEN 'null'
                    THEN TO_DATE('31.12.9999', 'DD.MM.YYYY')
                ELSE TO_DATE('@ShippingDateL@', 'DD.MM.YYYY')
            END
        )
    )

------------------- BELGE NO FILTRESI -------------------

AND (PIM.DOC_NO >= '@DocNoF@' OR '@DocNoF@' = 'null')
AND (PIM.DOC_NO <= '@DocNoL@' OR '@DocNoL@' = 'null')

------------------- ALIS SATIS FILTRESI -------------------

AND
    (
        (PIM.PURCHASE_SALES = 1 AND '@Alis@' = 'True')
        OR
        (PIM.PURCHASE_SALES = 2 AND '@Satis@' = 'True')
    )

------------------- KATEGORI FILTRESI -------------------

AND
    (
        C01.CATEGORIES_CODE IN
        (
            SELECT CODE
            FROM RP_SPLIT('@Categories1Codes@')
        )
        OR '@Categories1Codes@' = 'null'
    )

AND
    (
        C02.CATEGORIES_CODE IN
        (
            SELECT CODE
            FROM RP_SPLIT('@Categories2Codes@')
        )
        OR '@Categories2Codes@' = 'null'
    )

ORDER BY
    CMP.CO_CODE,
    BRA.BRANCH_CODE,
    PIM.DOC_DATE,
    PIM.ORDER_M_ID,
    PID.LINE_NO
