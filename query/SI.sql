/* Requête : SI */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT [Jou].[TYPEFIN], [PaiemDet].[Date], [Jou].[JOURNAL], [PaiemExt].[SI]
FROM (Jou INNER JOIN PaiemExt ON [Jou].[CODEJ]=[PaiemExt].[IdJou]) INNER JOIN PaiemDet ON [PaiemExt].[Id]=[PaiemDet].[IdExt]
GROUP BY [Jou].[TYPEFIN], [PaiemDet].[Date], [Jou].[JOURNAL], [PaiemExt].[SI]
HAVING (((Jou.TYPEFIN)="C") And ((PaiemDet.Date)=forms!frmdatecaisse!txtdebut));

