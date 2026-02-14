/* Requête : Ctl11_VI_CR */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, TITRE3, MONTANT1, MONTANT2, Rem )
SELECT PaiemExt.DateExtrait, 20 AS Expr6, "RESERVE" AS Expr5, 50 AS Expr3, "RESERVE" AS Expr2, 20 AS Expr4, "TRANSFERT CAISSE -> RESERVE" AS Expr1, Tiers.Nom, PaiemDet.Montant AS Montant1, PaiemDet.montant AS Montant2, PaiemDet.Rem
FROM Tiers INNER JOIN (PaiemExt INNER JOIN PaiemDet ON PaiemExt.Id=PaiemDet.IdExt) ON Tiers.id=PaiemDet.Tiers
WHERE (((PaiemExt.DateExtrait)=Formulaires!frmLiqBal!FrmLiqBalJour.Form!DateTicket) And ((PaiemExt.IdJou)="RES") And ((PaiemDet.CodeVi)="CR") And ((Tiers.Ref)="VI"));

