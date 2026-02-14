/* Requête : QryDoc2 */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT QryDoc1.idLigne, QryDoc1.Id, QryDoc1.Cle1 AS art, QryDoc1.Jou, QryDoc1.NomJou, QryDoc1.Date, QryDoc1.DateEch, QryDoc1.Ref, QryDoc1.rem, QryDoc1.Doc, QryDoc1.cli, QryDoc1.Nom, QryDoc1.Contact, QryDoc1.Adr, QryDoc1.cp, QryDoc1.ville, QryDoc1.Tel, QryDoc1.Fax, QryDoc1.Gsm, QryDoc1.IdArt, QryDoc1.Designation, QryDoc1.Q, QryDoc1.Pu, QryDoc1.Remise, QryDoc1.TotalHtva, QryDoc1.TauxTva, QryDoc1.Tva, QryDoc1.Total, QryDoc1.numtva, QryDoc1.TotHtva, QryDoc1.TotTva, QryDoc1.TotTvac, QryDoc1.Tva1, QryDoc1.Tva2, QryDoc1.Tva3, QryDoc1.Tva4, QryDoc1.Tva5, QryDoc1.Htva1, QryDoc1.Htva2, QryDoc1.Htva3, QryDoc1.Htva4, QryDoc1.Htva5, QryDoc1.TvaC1, QryDoc1.TvaC2, QryDoc1.TvaC3, QryDoc1.TvaC4, QryDoc1.TvaC5, QryDoc1.Imprimé, QryDoc1.Acpt, InfoSoc.N°, InfoSoc.NomSoc, InfoSoc.AdresseSoc, InfoSoc.CpSoc, InfoSoc.VilleSoc, InfoSoc.PaysSoc, InfoSoc.TelSoc, InfoSoc.GsmSoc, InfoSoc.NumTvaSoc, InfoSoc.BqueSoc, InfoSoc.FaxSoc, InfoSoc.Ligne1, InfoSoc.Ligne2, QryDoc1.DateLiv
FROM InfoSoc, QryDoc1
ORDER BY QryDoc1.idLigne;

