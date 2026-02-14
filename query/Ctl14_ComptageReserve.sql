/* Requête : Ctl14_ComptageReserve */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2, Rem )
SELECT Comptage.DateComptage AS Expr1, 20 AS Expr5, "RESERVE" AS Expr6, 50 AS Expr3, "RESERVE" AS Expr1, 50 AS Expr4, "COMPTAGE" AS Expr2, Sum(Comptage.total) AS Total, Sum(Comptage.total) AS Total2, Comptage.Rem AS Expr7
FROM Comptage
GROUP BY Comptage.DateComptage, 20, "RESERVE", 50, "COMPTAGE", Comptage.Rem, "RESERVE", 50, Comptage.jrnl
HAVING ((([Comptage].[DateComptage])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]) AND (([Comptage].[jrnl])="RES"));

