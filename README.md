# Risques des banques européennes : qui résisterait à un choc ?

Ce projet mesure la solidité de 119 banques de 25 pays à partir de l'exercice de transparence 2025 de l'Autorité bancaire européenne (EBA), puis simule un choc sur les prêts et les dettes d'État pour voir jusqu'où descendrait leur capital. Les données officielles arrivent en trois fichiers codés qui totalisent 1,2 million de lignes ; elles sont réduites en Python à six tables, lues par un rapport Power BI.

**Outils** : Python (pandas), Power BI (modèle en étoile, 84 mesures DAX, curseurs de simulation, sécurité par ligne, page d'extraction).

![Vue d'ensemble](images/page1.png)

## Ce que montrent les données

Au 30 juin 2025, les 119 banques affichent un ratio CET1 agrégé de 16,2 %, c'est-à-dire 16,2 € de fonds propres durs pour 100 € d'actifs pondérés par leur risque. La médiane est plus élevée (18,0 %), car les petites banques détiennent en proportion plus de capital que les grandes. Les prêts douteux représentent 2,15 % des encours et 42 % de leur montant est déjà provisionné.

| Banque française | Ratio CET1 | Taux de douteux |
|---|---|---|
| BNP Paribas | 12,5 % | 2,8 % |
| Société Générale | 13,5 % | 2,8 % |
| BPCE | 16,3 % | 2,6 % |
| Crédit Agricole | 17,6 % | 2,0 % |

Trois constats ressortent du rapport :

- La moyenne cache de forts écarts entre portefeuilles. Le crédit immobilier aux ménages compte 1,3 % de douteux, contre 5,3 % pour le crédit à la consommation et 4,4 % pour les PME. Du côté des entreprises, la construction (6,4 %) et l'hôtellerie-restauration (5,6 %) sont les secteurs les plus touchés.
- Le stade 2, qui regroupe les prêts encore remboursés mais dont le risque a nettement augmenté, atteint 8,8 % des encours. Il constitue le signal à suivre avant l'apparition des défauts.
- Les banques détiennent 3 914 Md€ de dettes d'État, soit 2,4 fois leurs fonds propres durs, et presque la moitié arrive à échéance dans plus de cinq ans. Cette part est la plus sensible à une hausse des taux.

![Qualité du crédit](images/page2.png)
![Concentration](images/page3.png)

## Le test de résistance

Quatre curseurs permettent de construire un scénario : hausse du taux de défaut, perte en cas de défaut, décote des dettes souveraines et hausse des actifs pondérés. Avec les valeurs par défaut (4 points, 45 %, 5 % et 5 %), les pertes atteignent 362 Md€. Une année de résultat avant provisions en absorbe 319, et le ratio CET1 agrégé passe de 16,2 % à 15,0 %.

![Test de résistance](images/page4.png)

Le choc le plus coûteux vient des dettes d'État (2,0 points de ratio) et non des crédits (1,6 point au total). Deux banques, SBAB et Deutsche Pfandbriefbank, descendent sous 10 %. BNP Paribas reste à 11,1 % et la Société Générale à 12,2 %.

Cinq établissements de financement public, comme SFIL ou Kommuninvest, sont exclus du classement. Leur bilan est presque entièrement composé de créances sur des collectivités et des États, si bien qu'une décote uniforme leur ferait perdre plusieurs fois leur capital sans refléter leur risque réel.

## Comment le rapport est construit

Le modèle suit un schéma en étoile : une dimension Banques et une dimension Dates filtrent cinq tables de faits (trimestres, portefeuilles, pays, secteurs, dettes souveraines). Les ratios sont toujours recalculés à partir des montants, car une moyenne de ratios donnerait le même poids à une banque locale et à BNP Paribas :

```dax
Ratio CET1 = DIVIDE ( [CET1], [RWA] )

CET1 =
VAR d = [Dernière date]
RETURN CALCULATE ( SUM ( Trimestres[cet1] ), Dates[date] = d ) / 1000
```

Le capital est un stock : on le lit au dernier trimestre visible, on ne l'additionne pas d'un trimestre à l'autre. Les résultats, publiés en cumul depuis janvier, sont ramenés à l'année avant d'être comparés.

La perte sur un portefeuille multiplie les prêts encore sains par la hausse du taux de défaut puis par la perte en cas de défaut :

```dax
Perte PME =
VAR sain =
    CALCULATE (
        [Encours portefeuille] - [Douteux portefeuille],
        KEEPFILTERS ( Portefeuilles[portefeuille] = "PME" )
    )
RETURN
    - sain * [Hausse du taux de douteux (points) choisi] / 100
        * [Perte en cas de défaut (%) choisi] / 100
```

Un clic droit sur une banque ouvre sa fiche détaillée, le survol d'une bulle affiche ses chiffres clés et le rôle « Banques françaises » montre comment limiter l'accès d'un utilisateur à son périmètre.

## Contrôles

Le script Python s'arrête si une ligne apparaît en double, si les composantes des actifs pondérés expliquent moins de 97 % de leur total ou le dépassent, ou si un ratio CET1 sort des bornes plausibles. Les mesures DAX ont été comparées aux résultats Python : ratio CET1, ratio de levier, taux de douteux, stade 2, couverture et rentabilité sont identiques.

## Limites

Le choc est instantané et uniforme, alors que l'exercice officiel de l'EBA projette trois années de résultats sous un scénario macroéconomique propre à chaque pays. Le portefeuille PME et l'immobilier commercial se recoupent en partie, ce qui rend la simulation un peu trop sévère. La décote s'applique à toutes les dettes d'État, y compris celles que la banque garde jusqu'à l'échéance et dont la baisse n'apparaîtrait pas en comptabilité. L'impôt et les dividendes ne sont pas pris en compte.

Le taux de douteux est rapporté aux prêts hors liquidités en banque centrale, ce qui le place un peu au-dessus du ratio officiel de l'EBA. Cinq banques n'ont pas de données pour mars 2025 et douze ne publient pas leur compte de résultat dans cet exercice.

## Ouvrir le rapport Power BI

Le rapport est enregistré au format projet (PBIP), entièrement en fichiers texte : chaque mesure DAX et chaque visuel se lisent dans le dépôt.

1. Ouvrir `powerbi/Risques_banques.pbip` avec Power BI Desktop.
2. Dans Transformer les données, puis Modifier les paramètres, remplacer `Dossier` par le chemin de `powerbi/donnees` sur sa machine, sans oublier la barre oblique finale.
3. Cliquer sur Actualiser.

Les mesures sont rangées par dossiers et les mesures de calcul portent une description. La page masquée « Contrôles et méthode » vérifie la cohérence des calculs, et `powerbi/controles.dax` contient les requêtes de vérification à coller dans la vue requête DAX.

## Refaire les calculs

```
pip install -r requirements.txt
python preparer.py    # télécharge les fichiers de l'EBA (environ 230 Mo) et écrit les six tables
python rapport.py     # reconstruit le rapport Power BI à partir de sa description
```

Source : EBA, *2025 EU-wide transparency exercise*.
