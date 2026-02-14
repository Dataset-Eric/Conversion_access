/* Requête : Tva_1 */
/* Type    : UPDATE */
/* ---------------------------------------- */

UPDATE Tva, PiedsV INNER JOIN LigneV ON PiedsV.Id = LigneV.IdVente SET PiedsV.Htva1 = calculHtva([q],[pu],[remise]), PiedsV.Tva1 = calculTva([q],[pu],[remise],[taux]), PiedsV.TvaC1 = calculTotal([q],[pu],[remise],[taux])
WHERE (Tva.Code="1") And (LigneV.TauxTva=tva!taux);

