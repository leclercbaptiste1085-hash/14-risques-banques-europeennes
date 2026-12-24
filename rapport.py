"""Construit le rapport Power BI « Risques bancaires » (powerbi/Risques_banques.pbip)."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent / "outils"))
from pbip import ALERTE, BON, ENCRE, GW, GX, MARINE, MAUVAIS, NEUTRE, Rapport

r = Rapport(Path(__file__).parent, "Risques_banques", "Risques des banques européennes")
r.csv("Banques", "banques.csv", {"lei": "-text", "banque": "text", "pays": "text", "code_pays": "text"},
      calculs={"Modèle": ('IF ( Banques[banque] IN { "SFIL", "Kommuninvest", "NWB Bank", "BNG Bank", "MuniFin" }, "Financement public", "Autres banques" )', "text")})
num = lambda f, *t: {c: t[i] if i < len(t) else "num" for i, c in enumerate((r.racine / "donnees" / f).read_text(encoding="utf-8").split("\n")[0].strip().split(","))}
r.csv("Trimestres", "banque_trimestre.csv", num("banque_trimestre.csv", "-text", "-date"))
r.csv("Portefeuilles", "portefeuilles.csv", num("portefeuilles.csv", "-text", "-date", "text"))
r.csv("CreditPays", "credit_pays.csv", num("credit_pays.csv", "-text", "-text", "text", "text", "text"))
r.csv("Secteurs", "secteurs.csv", num("secteurs.csv", "-text", "text"))
r.csv("Souverains", "souverains.csv", num("souverains.csv", "-text", "text", "-int", "text"), {"echeance": "ordre_echeance"})
r.calc("Dates", '''SELECTCOLUMNS (
    DISTINCT ( Trimestres[date] ),
    "date", Trimestres[date],
    "Trimestre", "T" & QUARTER ( Trimestres[date] ) & " " & YEAR ( Trimestres[date] ),
    "Ordre", YEAR ( Trimestres[date] ) * 10 + QUARTER ( Trimestres[date] )
)''', {"date": "-date", "Trimestre": "text", "Ordre": "-int"}, {"Trimestre": "Ordre"}, {"date": "dd/mm/yyyy"})
r.liste("Risques", "Risque", ["Crédit", "Opérationnel", "Marché", "Contrepartie", "CVA", "Titrisation", "Plancher et divers"])
r.liste("Etapes", "Étape", ["CET1 actuel", "Résultat annuel", "Habitat", "Conso.", "PME", "Immo. pro.", "États", "RWA"])
for f in ("Trimestres", "Portefeuilles", "CreditPays", "Secteurs", "Souverains"):
    r.rel(f + "[lei]", "Banques[lei]")
r.rel("Trimestres[date]", "Dates[date]"); r.rel("Portefeuilles[date]", "Dates[date]")
r.curseur("Hausse du taux de douteux (points)", 0, 10, 0.5, 4, "0.0")
r.curseur("Perte en cas de défaut (%)", 20, 70, 5, 45, "0")
r.curseur("Décote des dettes souveraines (%)", 0, 20, 1, 5, "0")
r.curseur("Hausse des RWA (%)", 0, 20, 1, 5, "0")
r.role("Banques françaises", "Banques", 'Banques[pays] = "France"', "Exemple de sécurité au niveau des lignes : ne montre que les banques françaises.")

PCT, MD, PT = "0.0 %", '#,0 "Md€"', '+0.0 "pt";-0.0 "pt";0.0 "pt"'
m = r.mesure
# Base : tout se lit au dernier trimestre visible, sauf dans les graphiques par trimestre
m("Dernière date", "CALCULATE ( MAX ( Trimestres[date] ), REMOVEFILTERS ( Banques ) )", "dd/mm/yyyy", "1. Base", "Dernier trimestre visible dans le contexte de filtre.")
for nom, col, desc in [("CET1", "cet1", "Fonds propres durs"), ("RWA", "rwa", "Actifs pondérés par les risques"), ("Fonds propres Tier 1", "tier1_levier", "Tier 1 du ratio de levier"), ("Exposition levier", "exposition_levier", "Dénominateur du ratio de levier"),
                       ("Encours de prêts", "prets_encours", "Prêts et avances, valeur brute"), ("Prêts douteux", "prets_encours_npl", "Prêts non performants"), ("Prêts en stade 2", "prets_encours_stade2", "Prêts dont le risque s'est nettement dégradé"),
                       ("Provisions sur douteux", "couv_npl", "Dépréciations sur prêts non performants"), ("Garanties sur douteux", "garanties_npl", "Sûretés reçues sur prêts non performants")]:
    m(nom, f"VAR d = [Dernière date]\nRETURN CALCULATE ( SUM ( Trimestres[{col}] ), Dates[date] = d ) / 1000", MD, "1. Base", f"{desc}, en milliards d'euros, au dernier trimestre visible.")
for nom, col in [("Résultat net annualisé", "resultat_net"), ("Produit net bancaire annualisé", "pnb"), ("Coût du risque annualisé", "cout_du_risque")]:
    m(nom, f"VAR d = [Dernière date]\nRETURN CALCULATE ( SUMX ( Trimestres, Trimestres[{col}] * Trimestres[annualisation] ), Dates[date] = d ) / 1000", MD, "1. Base", "Montant cumulé depuis janvier, ramené à l'année.")
m("Frais de gestion annualisés", "VAR d = [Dernière date]\nRETURN CALCULATE ( SUMX ( Trimestres, ( Trimestres[frais_admin] + Trimestres[amortissements] ) * Trimestres[annualisation] ), Dates[date] = d ) / 1000", MD, "1. Base", "Frais administratifs et amortissements, ramenés à l'année.")
m("Capitaux propres", "VAR d = [Dernière date]\nRETURN CALCULATE ( SUM ( Trimestres[capitaux_propres] ), Dates[date] = d ) / 1000", MD, "1. Base", "Capitaux propres comptables.")
R = "2. Ratios"
m("Ratio CET1", "DIVIDE ( [CET1], [RWA] )", PCT, R, "CET1 / RWA. Agrégé sur plusieurs banques, il est pondéré par leur taille.")
m("Ratio de levier", "DIVIDE ( [Fonds propres Tier 1], [Exposition levier] )", PCT, R, "Tier 1 / exposition totale, minimum réglementaire de 3 %.")
m("Taux de douteux", "DIVIDE ( [Prêts douteux], [Encours de prêts] )", "0.00 %", R, "Prêts non performants / encours brut.")
m("Part en stade 2", "DIVIDE ( [Prêts en stade 2], [Encours de prêts] )", PCT, R, "Signal avancé : prêts sains mais dégradés.")
m("Taux de couverture", "DIVIDE ( [Provisions sur douteux], [Prêts douteux] )", PCT, R, "Part des douteux déjà provisionnée.")
m("Texas ratio", "DIVIDE ( [Prêts douteux], [Capitaux propres] + [Provisions sur douteux] )", PCT, R, "Douteux / (capitaux propres + provisions). Au-delà de 100 %, les douteux dépassent les réserves.")
m("ROE annualisé", "DIVIDE ( [Résultat net annualisé], [Capitaux propres] )", PCT, R, "Rentabilité des capitaux propres.")
m("Coefficient d'exploitation", "DIVIDE ( [Frais de gestion annualisés], [Produit net bancaire annualisé] )", PCT, R, "Frais / produit net bancaire.")
m("Densité des RWA", "DIVIDE ( [RWA], [Exposition levier] )", PCT, R, "RWA / exposition de levier : poids moyen du risque selon la banque.")
m("Coût du risque (pb)", "DIVIDE ( [Coût du risque annualisé], [Encours de prêts] ) * 10000", "0", R, "Dotations annualisées pour 10 000 euros prêtés.")
m("CET1 médian", "VAR d = [Dernière date]\nRETURN\n    MEDIANX (\n        CALCULATETABLE ( VALUES ( Banques[banque] ), ALL ( Banques ) ),\n        CALCULATE ( [Ratio CET1], ALLEXCEPT ( Banques, Banques[banque] ), Dates[date] = d )\n    )", PCT, R, "Médiane des 119 banques, insensible aux filtres de banque et de pays.")
m("Variation CET1 depuis le premier trimestre", "VAR p = CALCULATE ( MIN ( Trimestres[date] ), REMOVEFILTERS ( Banques ) )\nRETURN ( [Ratio CET1] - CALCULATE ( [Ratio CET1], Dates[date] = p ) ) * 100", PT, R, "Évolution du ratio CET1 depuis septembre 2024, en points.")
m("Variation douteux depuis le premier trimestre", "VAR p = CALCULATE ( MIN ( Trimestres[date] ), REMOVEFILTERS ( Banques ) )\nRETURN ( [Taux de douteux] - CALCULATE ( [Taux de douteux], Dates[date] = p ) ) * 100", '+0.00 "pt";-0.00 "pt";0.00 "pt"', R, "Évolution du taux de douteux depuis septembre 2024, en points.")
m("RWA par risque", "VAR d = [Dernière date]\nRETURN CALCULATE (\n    SWITCH (\n        SELECTEDVALUE ( Risques[Ordre] ),\n        1, SUM ( Trimestres[rwa_credit] ),\n        2, SUM ( Trimestres[rwa_operationnel] ),\n        3, SUM ( Trimestres[rwa_marche] ),\n        4, SUM ( Trimestres[rwa_contrepartie] ),\n        5, SUM ( Trimestres[rwa_cva] ),\n        6, SUM ( Trimestres[rwa_titrisation] ),\n        7, SUM ( Trimestres[rwa_autres] ),\n        SUM ( Trimestres[rwa] )\n    ), Dates[date] = d ) / 1000", MD, "3. RWA", "Ventile les RWA selon la table déconnectée Risques.")
m("Part des RWA", "DIVIDE ( [RWA par risque], [RWA] )", PCT, "3. RWA", "Poids de chaque risque dans le total.")
P = "4. Portefeuilles"
for nom, col in [("Encours portefeuille", "encours"), ("Douteux portefeuille", "npl"), ("Stade 2 portefeuille", "stade2"), ("Provisions portefeuille", "prov_npl")]:
    m(nom, f"VAR d = [Dernière date]\nRETURN CALCULATE ( SUM ( Portefeuilles[{col}] ), Dates[date] = d ) / 1000", MD, P, "Milliards d'euros, par portefeuille de prêts.")
m("Taux de douteux portefeuille", "DIVIDE ( [Douteux portefeuille], [Encours portefeuille] )", PCT, P, "Douteux / encours du portefeuille.")
m("Stade 2 portefeuille %", "DIVIDE ( [Stade 2 portefeuille], [Encours portefeuille] )", PCT, P, "Part en stade 2 du portefeuille.")
m("Couverture portefeuille", "DIVIDE ( [Provisions portefeuille], [Douteux portefeuille] )", PCT, P, "Douteux déjà provisionnés.")
m("Encours sectoriel", "SUM ( Secteurs[encours] ) / 1000", MD, P, "Prêts aux entreprises par secteur, juin 2025.")
m("Douteux sectoriel", "DIVIDE ( SUM ( Secteurs[npl] ), SUM ( Secteurs[encours] ) )", PCT, P, "Taux de douteux du secteur.")
m("Part du secteur", "DIVIDE ( [Encours sectoriel], CALCULATE ( [Encours sectoriel], ALLSELECTED ( Secteurs[secteur] ) ) )", PCT, P, "Poids du secteur dans les prêts aux entreprises.")
K = "5. Concentration"
m("Exposition crédit", "SUM ( CreditPays[exposition] ) / 1000", MD, K, "Exposition réglementaire par pays de contrepartie, juin 2025.")
m("Poids de risque", "DIVIDE ( SUM ( CreditPays[rwa] ), SUM ( CreditPays[exposition] ) )", PCT, K, "RWA / exposition : prudence du calcul, par classe et par approche.")
m("Part du pays", "DIVIDE ( [Exposition crédit], CALCULATE ( [Exposition crédit], ALLSELECTED ( CreditPays[pays_contrepartie] ) ) )", PCT, K, "Poids du pays de contrepartie.")
m("Indice de concentration", "VAR total = [Exposition crédit]\nRETURN SUMX ( VALUES ( CreditPays[pays_contrepartie] ), DIVIDE ( [Exposition crédit], total ) ^ 2 ) * 10000", "#,0", K, "Indice de Herfindahl par pays, de 0 (dispersé) à 10 000 (un seul pays).")
m("Dette souveraine", "SUM ( Souverains[montant] ) / 1000", MD, K, "Titres et prêts souverains au bilan, juin 2025.")
m("Dette souveraine / CET1", "DIVIDE ( [Dette souveraine], [CET1] )", "0.0 %", K, "Mesure le lien entre la banque et les États.")
m("Dette souveraine à plus de 5 ans", "DIVIDE ( CALCULATE ( [Dette souveraine], Souverains[ordre_echeance] >= 6 ), [Dette souveraine] )", PCT, K, "Part longue, la plus sensible aux taux.")
S = "6. Test de résistance"
for nom, pf in [("immobilier des ménages", "Crédit immobilier aux ménages"), ("consommation", "Crédit à la consommation"), ("PME", "PME"), ("immobilier commercial", "Immobilier commercial")]:
    m(f"Perte {nom}", f'VAR sain = CALCULATE ( [Encours portefeuille] - [Douteux portefeuille], KEEPFILTERS ( Portefeuilles[portefeuille] = "{pf}" ) )\nRETURN - sain * [Hausse du taux de douteux (points) choisi] / 100 * [Perte en cas de défaut (%) choisi] / 100', MD, S, "Encours sain × hausse du taux de défaut × perte en cas de défaut.")
m("Perte souveraine", "- [Dette souveraine] * [Décote des dettes souveraines (%) choisi] / 100", MD, S, "Dette souveraine × décote, comme si tout était évalué au marché.")
m("Résultat avant provisions", "[Produit net bancaire annualisé] - [Frais de gestion annualisés]", MD, S, "Première ligne de défense : une année de résultat brut d'exploitation.")
m("Perte totale", "[Perte immobilier des ménages] + [Perte consommation] + [Perte PME] + [Perte immobilier commercial] + [Perte souveraine]", MD, S, "Somme des cinq pertes, avant résultat.")
m("Part de l'immobilier commercial et PME", "0.25", PCT, S, "Recouvrement supposé entre PME et immobilier commercial, retiré des pertes PME.")
m("CET1 après choc", "[CET1] + [Résultat avant provisions] + [Perte totale]", MD, S, "Fonds propres durs après absorption des pertes, avant impôt et dividendes.")
m("RWA après choc", "[RWA] * ( 1 + [Hausse des RWA (%) choisi] / 100 )", MD, S, "Les notations se dégradent, donc les RWA montent.")
m("Ratio CET1 après choc", "DIVIDE ( [CET1 après choc], [RWA après choc] )", PCT, S, "Ratio de solvabilité à l'issue du scénario.")
m("Points perdus", "( [Ratio CET1 après choc] - [Ratio CET1] ) * 100", PT, S, "Effet du scénario sur le ratio CET1.")
m("Banques sous 10 %", 'COUNTROWS ( FILTER ( CALCULATETABLE ( VALUES ( Banques[banque] ), KEEPFILTERS ( Banques[Modèle] = "Autres banques" ) ), NOT ISBLANK ( [Ratio CET1 après choc] ) && [Ratio CET1 après choc] < 0.10 ) ) + 0', "0", S, "Banques dont le ratio passe sous 10 %, ordre de grandeur des exigences totales. Hors banques de financement public, dont le bilan est presque entièrement souverain.")
m("Ratio après choc hors financement public", 'CALCULATE ( [Ratio CET1 après choc], KEEPFILTERS ( Banques[Modèle] = "Autres banques" ) )', PCT, S, "Même ratio, sans les cinq banques qui prêtent aux collectivités.")
m("Pont CET1 (points)", """VAR base = [RWA]
VAR apres = [RWA après choc]
RETURN
    SWITCH (
        SELECTEDVALUE ( Etapes[Ordre] ),
        1, [Ratio CET1],
        2, DIVIDE ( [Résultat avant provisions], base ),
        3, DIVIDE ( [Perte immobilier des ménages], base ),
        4, DIVIDE ( [Perte consommation], base ),
        5, DIVIDE ( [Perte PME], base ),
        6, DIVIDE ( [Perte immobilier commercial], base ),
        7, DIVIDE ( [Perte souveraine], base ),
        8, DIVIDE ( [CET1 après choc], apres ) - DIVIDE ( [CET1 après choc], base ),
        [Ratio CET1 après choc]
    ) * 100""", "0.0", S, "Contribution de chaque étape au ratio, en points. La somme des étapes redonne le ratio après choc.")
C = "7. Couleurs et textes"
m("Couleur CET1", f'SWITCH ( TRUE (), ISBLANK ( [Ratio CET1] ), BLANK (), [Ratio CET1] < 0.13, "#F9D5D3", [Ratio CET1] < 0.16, "#FCE9C6", "#D3EFDA" )', None, C, "Rouge sous 13 %, orange sous 16 %, vert au-delà.")
m("Couleur douteux", 'SWITCH ( TRUE (), ISBLANK ( [Taux de douteux] ), BLANK (), [Taux de douteux] > 0.04, "#F9D5D3", [Taux de douteux] > 0.025, "#FCE9C6", "#D3EFDA" )', None, C, "Rouge au-delà de 4 %.")
m("Couleur couverture", 'SWITCH ( TRUE (), ISBLANK ( [Taux de couverture] ), BLANK (), [Taux de couverture] < 0.30, "#F9D5D3", [Taux de couverture] < 0.45, "#FCE9C6", "#D3EFDA" )', None, C, "Rouge sous 30 %.")
m("Couleur après choc", f'SWITCH ( TRUE (), ISBLANK ( [Ratio CET1 après choc] ), BLANK (), [Ratio CET1 après choc] < 0.08, "{MAUVAIS}", [Ratio CET1 après choc] < 0.10, "#E08A1E", "#257DE0" )', None, C, "Rouge sous 8 %, orange sous 10 %.")
m("Couleur pays", 'IF ( SELECTEDVALUE ( Banques[pays] ) = "France", "#F47230", "#257DE0" )', None, C, "Met la France en évidence.")
m("Périmètre", 'IF ( HASONEVALUE ( Banques[banque] ), VALUES ( Banques[banque] ), IF ( HASONEVALUE ( Banques[pays] ), VALUES ( Banques[pays] ) & ", " & DISTINCTCOUNT ( Trimestres[lei] ) & " banques", DISTINCTCOUNT ( Trimestres[lei] ) & " banques de " & DISTINCTCOUNT ( Banques[pays] ) & " pays" ) )', None, C, "Texte du périmètre filtré.")
m("Message synthèse", '[Périmètre] & " : ratio CET1 de " & FORMAT ( [Ratio CET1], "0.0 %" ) & ", taux de douteux de " & FORMAT ( [Taux de douteux], "0.0 %" ) & " dont " & FORMAT ( [Taux de couverture], "0 %" ) & " déjà provisionnés"', None, C, "Phrase d'en-tête, recalculée selon les filtres.")
m("Message crédit", '[Périmètre] & " : " & FORMAT ( [Part en stade 2], "0.0 %" ) & " des prêts sont en stade 2, premier signal de dégradation avant le défaut"', None, C, "Phrase d'en-tête.")
m("Message concentration", '[Périmètre] & " : " & FORMAT ( [Dette souveraine], "#,0" ) & " Md€ de dette souveraine, soit " & FORMAT ( [Dette souveraine / CET1], "0 %" ) & " des fonds propres durs"', None, C, "Phrase d'en-tête.")
m("Message choc", '"Le scénario fait passer le ratio CET1 de " & FORMAT ( [Ratio CET1], "0.0 %" ) & " à " & FORMAT ( [Ratio CET1 après choc], "0.0 %" ) & " ; " & [Banques sous 10 %] & " banques descendent sous 10 %"', None, C, "Phrase d'en-tête.")
m("Sous CET1", '"Médiane des banques " & FORMAT ( [CET1 médian], "0.0 %" )', None, C)
m("Sous douteux", 'FORMAT ( [Prêts douteux], "#,0" ) & " Md€, " & FORMAT ( [Variation douteux depuis le premier trimestre], "+0.00;-0.00" ) & " pt en 9 mois"', None, C)
m("Sous couverture", 'FORMAT ( [Provisions sur douteux], "#,0" ) & " Md€ de provisions"', None, C)
m("Sous ROE", '"Coefficient d\'exploitation " & FORMAT ( [Coefficient d\'exploitation], "0 %" )', None, C)
m("Sous stade 2", 'FORMAT ( [Prêts en stade 2], "#,0" ) & " Md€ de prêts"', None, C)
m("Sous choc", 'FORMAT ( [Points perdus], "+0.0;-0.0" ) & " pt par rapport à aujourd\'hui"', None, C)
m("Contrôle RWA", "SUMX ( Risques, [RWA par risque] ) - [RWA]", "0.000", "8. Contrôles", "Doit valoir zéro : la ventilation redonne le total.")
m("Contrôle pont", "SUMX ( Etapes, [Pont CET1 (points)] ) - [Ratio CET1 après choc] * 100", "0.000", "8. Contrôles", "Doit valoir zéro : les étapes redonnent le ratio après choc.")
m("Contrôle échéances", "DISTINCTCOUNT ( Trimestres[lei] )", "0", "8. Contrôles", "Nombre de banques chargées, 119 attendues.")
r.mes = [x for x in r.mes if x[0] != "Part de l'immobilier commercial et PME"]

r.rail([("Banques[pays]", "Pays de la banque", {}), ("Banques[banque]", "Banque", {}), ("Dates[Trimestre]", "Trimestre", {"unique": True, "defaut": "T2 2025"})])

p = r.page("synthese", "Vue d'ensemble", "[Message synthèse]")
p.kpis([("Ratio CET1", "[Ratio CET1]", "[Sous CET1]"), ("Ratio de levier", "[Ratio de levier]", "Minimum réglementaire de 3 %"), ("Taux de prêts douteux", "[Taux de douteux]", "[Sous douteux]"),
        ("Couverture des douteux", "[Taux de couverture]", "[Sous couverture]"), ("ROE annualisé", "[ROE annualisé]", "[Sous ROE]")])
p.nuage(GX, 182, 620, 300, "Banques[banque]", "[Taux de douteux]", "[Ratio CET1]", "Solidité et qualité des prêts, banque par banque", "Taille = actifs pondérés ; en bas à droite, peu de capital et beaucoup de douteux", "[RWA]", nx="Taux de prêts douteux", ny="Ratio CET1", info="bulle", etiq=False,
        objets={"dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": {"Measure": {"Expression": {"SourceRef": {"Entity": "Mesures"}}, "Property": "Couleur pays"}}}}}}, "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}], "valueAxis": {"start": {"expr": {"Literal": {"Value": "0.08D"}}}, "end": {"expr": {"Literal": {"Value": "0.4D"}}}}})
p.barres(GX + 632, 182, 420, 300, "Risques[Risque]", "[RWA par risque]", "D'où viennent les actifs pondérés", "Milliards d'euros par type de risque", couleur="#257DE0")
p.matrice(GX, 494, GW, 216, ["Banques[pays]", "Banques[banque]"], ["[RWA]", "[Ratio CET1]", "[Ratio de levier]", "[Taux de douteux]", "[Part en stade 2]", "[Taux de couverture]", "[Texas ratio]", "[ROE annualisé]", "[Coefficient d'exploitation]"],
          "Tableau comparatif", "Déplier un pays pour voir ses banques ; clic droit pour ouvrir la fiche d'une banque", fonds={"[Ratio CET1]": "[Couleur CET1]", "[Taux de douteux]": "[Couleur douteux]", "[Taux de couverture]": "[Couleur couverture]"}, tri=("[RWA]", "Descending"), noms={"[RWA]": "RWA", "[Part en stade 2]": "Stade 2", "[Coefficient d'exploitation]": "Coeff. d'exploit."})

p = r.page("credit", "Qualité du crédit", "[Message crédit]")
p.kpis([("Encours de prêts", "[Encours de prêts]", "Prêts et avances, valeur brute"), ("Part en stade 2", "[Part en stade 2]", "[Sous stade 2]"), ("Taux de prêts douteux", "[Taux de douteux]", "[Sous douteux]"), ("Coût du risque (pb)", "[Coût du risque (pb)]", "Pour 10 000 € prêtés, par an"), ("Texas ratio", "[Texas ratio]", "Douteux / fonds et provisions")])
p.matrice(GX, 182, 520, 214, "Portefeuilles[portefeuille]", ["[Encours portefeuille]", "[Stade 2 portefeuille %]", "[Taux de douteux portefeuille]", "[Couverture portefeuille]"], "Les portefeuilles", "Les lignes « total » contiennent les autres : ne pas les additionner", total=False, noms={"[Encours portefeuille]": "Encours", "[Stade 2 portefeuille %]": "Stade 2", "[Taux de douteux portefeuille]": "Douteux", "[Couverture portefeuille]": "Couverture"}, tri=("[Encours portefeuille]", "Descending"), barres={"[Taux de douteux portefeuille]": "#9DC8F7"})
p.courbes(GX + 532, 182, 520, 214, "Dates[Trimestre]", ["[Taux de douteux portefeuille]"], "Évolution du taux de douteux", "Par portefeuille, sur quatre trimestres", serie="Portefeuilles[portefeuille]", libre="Trimestre")
p.barres(GX, 408, 520, 302, "Secteurs[secteur]", "[Douteux sectoriel]", "Taux de douteux par secteur d'activité", "Prêts aux entreprises, juin 2025", couleur="#F47230")
p.barres(GX + 532, 408, 520, 302, "Secteurs[secteur]", "[Encours sectoriel]", "Où sont prêtés les fonds", "Encours par secteur, milliards d'euros", couleur="#257DE0")

p = r.page("concentration", "Concentration", "[Message concentration]")
p.kpis([("Dette souveraine", "[Dette souveraine]", "Au bilan, juin 2025"), ("Dette souveraine / CET1", "[Dette souveraine / CET1]", "Lien entre banques et États"), ("Part à plus de 5 ans", "[Dette souveraine à plus de 5 ans]", "La plus sensible aux taux"), ("Indice de concentration", "[Indice de concentration]", "Très concentré dès 2 500"), ("Poids de risque moyen", "[Poids de risque]", "RWA / exposition de crédit")])
p.barres(GX, 182, 340, 528, "CreditPays[pays_contrepartie]", "[Exposition crédit]", "Expositions par pays de contrepartie", "Milliards d'euros, dix principaux pays déclarés par banque", couleur="#257DE0")
p.barres(GX + 352, 182, 340, 528, "Souverains[emetteur]", "[Dette souveraine]", "Dettes souveraines par émetteur", "Milliards d'euros", couleur="#00A888")
p.barres(GX + 704, 182, 348, 258, "Souverains[echeance]", "[Dette souveraine]", "Échéancier des dettes souveraines", "Milliards d'euros", horizontal=False, couleur="#00A888", tri=("Souverains[echeance]", "Ascending"))
p.barres(GX + 704, 452, 348, 258, "CreditPays[classe]", "[Poids de risque]", "Poids de risque selon la méthode", "À exposition égale, les modèles internes exigent moins de capital", serie="CreditPays[approche]")

p = r.page("resistance", "Test de résistance", "[Message choc]")
p.reglages([("Hausse du taux de douteux (points)", 4), ("Perte en cas de défaut (%)", 45), ("Décote des dettes souveraines (%)", 5), ("Hausse des RWA (%)", 5)])
p.kpis([("Ratio CET1 actuel", "[Ratio CET1]", "[Sous CET1]"), ("Ratio CET1 après choc", "[Ratio CET1 après choc]", "[Sous choc]", MAUVAIS), ("Pertes du scénario", "[Perte totale]", "Avant résultat de l'année"), ("Banques sous 10 %", "[Banques sous 10 %]", "Hors financement public")], y=152, h=94)
p.cascade(GX, 258, 640, 260, "Etapes[Étape]", "[Pont CET1 (points)]", "Du ratio actuel au ratio après choc", "En points de ratio CET1 ; le résultat de l'année absorbe une partie des pertes")
p.barres(GX + 652, 258, 400, 452, "Banques[banque]", "[Ratio après choc hors financement public]", "Ratio après choc par banque", "Du plus fragile au plus solide, hors financement public ; orange sous 10 %, rouge sous 8 %", couleur="[Couleur après choc]", tri=("[Ratio après choc hors financement public]", "Ascending"))
p.matrice(GX, 530, 640, 180, "Banques[pays]", ["[Ratio CET1]", "[Ratio CET1 après choc]", "[Points perdus]", "[Perte totale]", "[Banques sous 10 %]"], "Résultat par pays", None, noms={"[Ratio CET1 après choc]": "Après choc", "[Perte totale]": "Pertes"}, tri=("[Points perdus]", "Ascending"), encres={"[Ratio CET1 après choc]": "[Couleur après choc]"})

p = r.page("fiche", "Fiche banque", "[Message synthèse]", genre="Extraction:Banques[banque]")
p.kpis([("Ratio CET1", "[Ratio CET1]", "[Sous CET1]"), ("Ratio de levier", "[Ratio de levier]", "Minimum réglementaire de 3 %"), ("Taux de douteux", "[Taux de douteux]", "[Sous douteux]"), ("Couverture", "[Taux de couverture]", "[Sous couverture]"), ("CET1 après choc", "[Ratio CET1 après choc]", "[Sous choc]", MAUVAIS)])
p.courbes(GX, 182, 520, 256, "Dates[Trimestre]", "[Ratio CET1]", "Ratio CET1", "Quatre trimestres", etiq=True, libre="Trimestre")
p.barres(GX + 532, 182, 520, 256, "Risques[Risque]", "[RWA par risque]", "Actifs pondérés par risque", "Milliards d'euros", couleur="#257DE0")
p.barres(GX, 450, 520, 260, "CreditPays[pays_contrepartie]", "[Part du pays]", "Présence géographique", "Part des expositions de crédit", couleur="#257DE0")
p.barres(GX + 532, 450, 520, 260, "Portefeuilles[portefeuille]", "[Taux de douteux portefeuille]", "Taux de douteux par portefeuille", None, couleur="#F47230")

p = r.page("bulle", "Infobulle banque", None, genre="Tooltip", taille=(340, 210))
p.matrice(8, 8, 324, 194, "Banques[banque]", ["[Ratio CET1]", "[Taux de douteux]", "[RWA]"], None, total=False, noms={"[Ratio CET1]": "CET1", "[Taux de douteux]": "Douteux"})

p = r.page("controles", "Contrôles et méthode", "Page masquée : rapprochements et définitions", cachee=True)
p.kpis([("RWA ventilés - total", "[Contrôle RWA]", "Zéro attendu"), ("Pont - ratio après choc", "[Contrôle pont]", "Zéro attendu"), ("Banques chargées", "[Contrôle échéances]", "119 attendues")])
p.note(GX, 182, GW, 300, ["**Source.** Exercice de transparence 2025 de l'Autorité bancaire européenne, données de septembre 2024 à juin 2025.",
                          "**Résultats.** L'EBA publie des montants cumulés depuis janvier ; ils sont ramenés à l'année (× 12/9, × 1, × 4, × 2).",
                          "**Test de résistance.** Choc instantané sur l'encours sain : hausse du taux de défaut × perte en cas de défaut. Il ne remplace pas l'exercice officiel, qui projette trois ans de résultats sous un scénario macroéconomique.",
                          "**Recouvrement.** Une PME peut aussi emprunter pour de l'immobilier commercial : les deux pertes se recoupent en partie, ce qui rend le scénario plus sévère."], taille=11, titre="Lecture")
if __name__ == "__main__":
    r.ecrire()
