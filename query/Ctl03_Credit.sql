/* Requête : Ctl03_Credit */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, TITRE3, TITRE4, MONTANT1, Montant2, Rem )
SELECT qryVentesCredits.DateTicket AS Expr1, 10 AS Expr5, "CAISSE" AS Expr6, 30 AS Expr2, "VENTES A CREDIT" AS Expr1, 20 AS Expr3, qryVentesCredits.Ref AS Expr4, qryVentesCredits.Nom AS Expr7, qryVentesCredits.TypeTiers AS Expr8, [Montant]*(-1) AS Montant1, [Montant2]*(-1) AS Montant3, qryVentesCredits.Rem AS Expr9
FROM qryVentesCredits
WHERE ((([qryVentesCredits].[DateTicket])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]));

