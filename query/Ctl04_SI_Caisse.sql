/* Requête : Ctl04_SI_Caisse */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2 )
SELECT PaiemExt.DateExtrait AS Expr1, 10 AS Expr5, "CAISSE" AS Expr6, 40 AS Expr1, "CAISSE" AS TITRE1, 10 AS Expr2, "SOLDE INITIAL" AS TITRE2, PaiemExt.SI AS SI1, PaiemExt.SI AS SI2
FROM PaiemExt
WHERE ((([PaiemExt].[DateExtrait])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]) AND (([PaiemExt].[IdJou])="CAISS"));

