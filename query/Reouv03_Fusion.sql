/* Requête : Reouv03_Fusion */
/* Type    : DATA-DEFINITION */
/* ---------------------------------------- */

SELECT TYPEJ, TiersId,Facture
FROM Reouv01_ven
UNION select TYPEJ, TiersId,Facture
from Reouv02_Ach;

