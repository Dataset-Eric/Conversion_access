/* Requête : Tva_Total */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT calculHtva([q],[pu],[remise]) AS TotalHtva, calculTva([q],[pu],[remise],[tauxtva]) AS TotalTva, calculTotal([q],[pu],[remise],[tauxtva]) AS Total
FROM PiedsV INNER JOIN LignesV ON PiedsV.[Id] = LignesV.IdVente;

