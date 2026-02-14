/* Requête : Ctl08_ComptageFC */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2, Rem )
SELECT Comptage.DateComptage AS Expr1, 10 AS Expr5, "CAISSE" AS Expr6, 46 AS Expr3, "COMPTAGE FOND DE CAISSE" AS Expr1, 50 AS Expr2, "COMPTAGE FOND DE CAISSE" AS Expr7, Sum(Comptage.total) AS Total, Sum(Comptage.total) AS Total2, Comptage.Rem AS Expr4
FROM Comptage
GROUP BY Comptage.DateComptage, 10, "CAISSE", 46, 50, "COMPTAGE FOND DE CAISSE", Comptage.Rem, "COMPTAGE FOND DE CAISSE", Comptage.jrnl
HAVING ((([Comptage].[DateComptage])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]) AND (([Comptage].[jrnl])="FC"));

