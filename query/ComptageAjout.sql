/* Requête : ComptageAjout */
/* Type    : APPEND */
/* ---------------------------------------- */

INSERT INTO comptage ( jrnl, DateComptage, CodeTypePaiem, unite )
SELECT "CAISS" AS Expr2, [Formulaires]![frmLiqBal]![FrmLiqBalJour]![dateticket] AS Expr1, TypeArgent.CodeAg AS Expr3, TypeArgent.unite AS Expr4
FROM TypeArgent
ORDER BY TypeArgent.ordre;

