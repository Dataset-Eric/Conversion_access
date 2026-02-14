/* Requête : vcs_lettrage */
/* Type    : SELECT */
/* ---------------------------------------- */

SELECT Vcs_Fact.TiersId, Vcs_Fact.vcs, Vcs_Fact.TotFact, vcs_paiem.totPaiem
FROM Vcs_Fact INNER JOIN vcs_paiem ON (Vcs_Fact.TotFact = vcs_paiem.totPaiem) AND (Vcs_Fact.vcs = vcs_paiem.vcs) AND (Vcs_Fact.TiersId = vcs_paiem.Tiers);

