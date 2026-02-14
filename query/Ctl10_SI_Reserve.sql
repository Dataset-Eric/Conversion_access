/* Requête : Ctl10_SI_Reserve */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2 )
SELECT PaiemExt.DateExtrait AS Expr1, 20 AS Expr4, "RESERVE" AS Expr3, 50 AS Expr1, "RESERVE" AS TITRE1, 10 AS Expr2, "SOLDE INITIAL" AS TITRE2, PaiemExt.SI AS SI1, PaiemExt.SI AS SI2
FROM PaiemExt
WHERE ((([PaiemExt].[DateExtrait])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]) AND (([PaiemExt].[IdJou])="RES"));

