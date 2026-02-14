/* Requête : QryDoc1 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Art.Cle1, QryDoc.Id, QryDoc.idLigne, QryDoc.Jou, QryDoc.NomJou, QryDoc.Date, QryDoc.Doc, QryDoc.DateEch, QryDoc.Ref, QryDoc.rem, QryDoc.cli, QryDoc.Nom, QryDoc.Contact, QryDoc.Adr, QryDoc.cp, QryDoc.ville, QryDoc.Tel, QryDoc.Fax, QryDoc.Gsm, QryDoc.numtva, QryDoc.IdArt, QryDoc.Designation, QryDoc.Q, QryDoc.Pu, QryDoc.Remise, QryDoc.TotalHtva, QryDoc.TauxTva, QryDoc.Expr1027, QryDoc.Total, QryDoc.Tva, QryDoc.TotHtva, QryDoc.TotTva, QryDoc.TotTvac, QryDoc.Tva1, QryDoc.Tva2, QryDoc.Tva3, QryDoc.Tva4, QryDoc.Tva5, QryDoc.Htva1, QryDoc.Htva2, QryDoc.Htva3, QryDoc.Htva4, QryDoc.Htva5, QryDoc.TvaC1, QryDoc.TvaC2, QryDoc.TvaC3, QryDoc.TvaC4, QryDoc.TvaC5, QryDoc.Imprimé, QryDoc.Acpt, QryDoc.DateLiv
FROM Art RIGHT JOIN QryDoc ON Art.Id=QryDoc.IdArt;

