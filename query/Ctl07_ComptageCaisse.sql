/* Requête : Ctl07_ComptageCaisse */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2, Rem )
SELECT Comptage.DateComptage AS Expr1, 10 AS Expr5, "CAISSE" AS Expr6, 45 AS Expr3, "COMPTAGE CAISSE" AS Expr1, 40 AS Expr4, "COMPTAGE" AS Expr2, Sum(Comptage.total) AS Total, Sum(Comptage.total) AS Total2, Comptage.Rem AS Expr7
FROM Comptage
GROUP BY Comptage.DateComptage, 10, "CAISSE", 45, "COMPTAGE CAISSE", 40, "COMPTAGE", Comptage.Rem, Comptage.jrnl
HAVING ((([Comptage].[DateComptage])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]) AND (([Comptage].[jrnl])="CAISS"));

