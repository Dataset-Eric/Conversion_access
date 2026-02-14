/* Requête : Ctl01_Bal */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2 )
SELECT LiqBalCalcule.DateTicket AS Expr1, 10 AS Expr5, "CAISSE" AS Expr6, 10 AS Expr1, "TICKET BALANCE" AS TITRE1, 10 AS Expr2, "CA" AS TITRE2, Sum(LiqBalCalcule.Total) AS Total, Sum(LiqBalCalcule.Total2) AS Total2
FROM LiqBalCalcule
GROUP BY LiqBalCalcule.DateTicket, "CAISSE", "TICKET BALANCE", 10, "CA", 10, 10
HAVING ((([LiqBalCalcule].[DateTicket])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]));

