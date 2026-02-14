/* Requête : QryDoc */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT PiedsV.Id, LignesV.Id AS idLigne, PiedsV.Jou, JouFact.Nom AS NomJou, PiedsV.Date, PiedsV.Doc, PiedsV.DateEch, PiedsV.Ref, PiedsV.rem, PiedsV.Ref AS cli, Tiers.Nom, Tiers.Contact, Tiers.Adresse AS Adr, Tiers.cp, Tiers.ville, Tiers.Tel, Tiers.Fax, Tiers.Gsm, Tiers.Tva AS numtva, LignesV.DateLiv, LignesV.IdArt, LignesV.Designation, LignesV.Q, LignesV.Pu, LignesV.Remise, LignesV.TotalHtva, LignesV.TauxTva, LignesV.Tva, LignesV.Total, LignesV.Tva, PiedsV.TotHtva, PiedsV.TotTva, PiedsV.TotTvac, PiedsV.Tva1, PiedsV.Tva2, PiedsV.Tva3, PiedsV.Tva4, PiedsV.Tva5, PiedsV.Htva1, PiedsV.Htva2, PiedsV.Htva3, PiedsV.Htva4, PiedsV.Htva5, PiedsV.TvaC1, PiedsV.TvaC2, PiedsV.TvaC3, PiedsV.TvaC4, PiedsV.TvaC5, PiedsV.Imprimé, PiedsV.Acpt
FROM JouFact INNER JOIN ((Tiers INNER JOIN PiedsV ON Tiers.id=PiedsV.IdCli) INNER JOIN LignesV ON PiedsV.Id=LignesV.IdVente) ON JouFact.Jou=PiedsV.Jou
ORDER BY LignesV.Id;

