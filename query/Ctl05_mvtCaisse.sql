/* Requête : Ctl05_mvtCaisse */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, TITRE3, TITRE4, MONTANT1, MONTANT2, Rem )
SELECT ControleCaiss.Date, 10 AS Expr5, "CAISSE" AS Expr6, 40 AS Expr1, "CAISSE" AS TITRE1, 20 AS Expr2, "MOUVEMENTS CAISSE" AS TITRE2, [controlecaiss]![Nom] AS TITRE3, Tiers.TypeTiers, ControleCaiss.mont, ControleCaiss.mont2, ControleCaiss.Rem
FROM ControleCaiss INNER JOIN Tiers ON ControleCaiss.Tiers=Tiers.id
WHERE (((ControleCaiss.Date)=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]))
ORDER BY Tiers.TypeTiers;

