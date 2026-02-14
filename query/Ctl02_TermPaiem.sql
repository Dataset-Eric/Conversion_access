/* Requête : Ctl02_TermPaiem */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO CtlCaisse ( [Date], ORDRE0, TITRE0, ORDRE1, TITRE1, ORDRE2, TITRE2, MONTANT1, MONTANT2 )
SELECT LiqTermPaiement.DateTicket AS Expr1, 10 AS Expr5, "CAISSE" AS Expr6, 20 AS Expr1, "TERMINAL PAIEMENT" AS TITRE1, 10 AS Expr2, LiqTermPaiement.operation AS TITRE2, Sum(LiqTermPaiement.Total) AS Total, Sum(LiqTermPaiement.Total2) AS Total2
FROM LiqTermPaiement
GROUP BY LiqTermPaiement.DateTicket, "CAISSE", 20, "TERMINAL PAIEMENT", 10, LiqTermPaiement.operation, 10
HAVING ((([LiqTermPaiement].[DateTicket])=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]));

