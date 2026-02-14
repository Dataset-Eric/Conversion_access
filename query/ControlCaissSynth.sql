/* Requête : ControlCaissSynth */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT LiquideBalanceJour.DateTicket, PaiemExt.IdJou, PaiemExt.SI AS SiCaisse, PaiemExt_1.IdJou, PaiemExt_1.SI AS SiReserve
FROM (LiquideBalanceJour LEFT JOIN PaiemExt ON LiquideBalanceJour.DateTicket=PaiemExt.DateExtrait) LEFT JOIN PaiemExt AS PaiemExt_1 ON LiquideBalanceJour.DateTicket=PaiemExt_1.DateExtrait
WHERE (((PaiemExt.IdJou)="CAISS") AND ((PaiemExt_1.IdJou)="RES"));

