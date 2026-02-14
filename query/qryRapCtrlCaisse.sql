/* Requête : qryRapCtrlCaisse */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT LiquideBalanceJour.DateTicket, LiquideBalanceJour.nbrClients, CtlCaisse.ID, CtlCaisse.Date, CtlCaisse.ORDRE0, CtlCaisse.TITRE0, CtlCaisse.ORDRE1, CtlCaisse.TITRE1, CtlCaisse.ORDRE2, CtlCaisse.TITRE2, CtlCaisse.ORDRE3, CtlCaisse.TITRE3, CtlCaisse.TITRE4, CtlCaisse.MONTANT1, CtlCaisse.MONTANT2, CtlCaisse.REM
FROM LiquideBalanceJour INNER JOIN CtlCaisse ON LiquideBalanceJour.DateTicket=CtlCaisse.DATE
WHERE (((LiquideBalanceJour.DateTicket)=[Formulaires]![frmLiqBal]![FrmLiqBalJour].[Form]![DateTicket]));

