"""Prépare la base de transparence 2025 de l'Autorité bancaire européenne (EBA) pour le rapport Power BI.

Télécharge les trois fichiers publics (230 Mo, conservés hors du dépôt), n'en garde que les postes utiles,
vérifie les totaux et écrit un modèle en étoile dans powerbi/donnees. Montants en millions d'euros.
"""
from pathlib import Path
import urllib.request

import numpy as np
import pandas as pd

ICI = Path(__file__).parent
SRC, BI = ICI / "donnees", ICI / "powerbi" / "donnees"
BI.mkdir(parents=True, exist_ok=True)
SRC.mkdir(exist_ok=True)
URL = "https://www.eba.europa.eu/assets/TE2025/Full_database/883401/"
FICHIERS = ["tr_cre.csv", "tr_oth.csv", "tr_sov.csv", "TR_Metadata.xlsx"]
PERIODES = {202409: "2024-09-30", 202412: "2024-12-31", 202503: "2025-03-31", 202506: "2025-06-30"}

POSTES = {  # code EBA -> colonne du fait banque
    2520102: "cet1", 2520133: "tier1", 2520101: "fonds_propres", 2520138: "rwa", 2520222: "rwa_plancher",
    2520201: "rwa_credit", 2520206: "rwa_contrepartie", 2520207: "rwa_cva", 2520209: "rwa_titrisation", 2520210: "rwa_marche", 2520215: "rwa_operationnel",
    2520903: "exposition_levier_t", 2520904: "exposition_levier", 2520901: "tier1_levier",
    2521010: "total_actif", 2521216: "capitaux_propres",
    2520301: "produits_interets", 2520304: "charges_interets", 2520309: "commissions", 2520316: "pnb", 2520317: "frais_admin", 2520318: "amortissements",
    2520319: "provisions", 2520324: "cout_du_risque", 2520332: "resultat_avant_impot", 2520335: "resultat_net",
}
CLASSES = {  # classe d'exposition EBA -> famille lisible
    103: "Souverains et banques centrales", 104: "Souverains et banques centrales", 105: "Souverains et banques centrales", 106: "Souverains et banques centrales",
    107: "Souverains et banques centrales", 203: "Banques", 303: "Entreprises", 404: "Particuliers et TPE", 501: "Immobilier (approche standard)",
}
PAYS_FR = {"AT": "Autriche", "BE": "Belgique", "BG": "Bulgarie", "CY": "Chypre", "CZ": "Tchéquie", "DE": "Allemagne", "DK": "Danemark", "EE": "Estonie",
           "ES": "Espagne", "FI": "Finlande", "FR": "France", "GR": "Grèce", "HR": "Croatie", "HU": "Hongrie", "IE": "Irlande", "IS": "Islande", "IT": "Italie",
           "LI": "Liechtenstein", "LT": "Lituanie", "LU": "Luxembourg", "LV": "Lettonie", "MT": "Malte", "NL": "Pays-Bas", "NO": "Norvège", "PL": "Pologne",
           "PT": "Portugal", "RO": "Roumanie", "SE": "Suède", "SI": "Slovénie", "SK": "Slovaquie", "OT": "Autres"}


def telecharger():
    for f in FICHIERS:
        if not (SRC / f).exists():
            print("téléchargement", f)
            req = urllib.request.Request(URL + f, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req) as r, open(SRC / f, "wb") as s:
                while bloc := r.read(1 << 20):
                    s.write(bloc)


def lire(f, colonnes):
    return pd.read_csv(SRC / f, usecols=colonnes, low_memory=False, encoding="utf-8")


SECTEURS = ["Agriculture", "Mines et carrières", "Industrie manufacturière", "Énergie", "Eau et déchets", "Construction", "Commerce", "Transport et entreposage",
            "Hébergement et restauration", "Information et communication", "Activités financières", "Immobilier", "Services spécialisés", "Services administratifs",
            "Administration publique", "Enseignement", "Santé et action sociale", "Arts et loisirs", "Autres services"]
PORTEFEUILLES = {301: "Entreprises (total)", 311: "PME", 312: "Immobilier commercial", 401: "Ménages (total)", 431: "Crédit immobilier aux ménages",
                 432: "Crédit à la consommation"}
MATURITES = {1: "0 à 3 mois", 2: "3 mois à 1 an", 3: "1 à 2 ans", 4: "2 à 3 ans", 5: "3 à 5 ans", 6: "5 à 10 ans", 7: "Plus de 10 ans"}
NOMS = {  # noms d'usage des grands groupes ; les autres gardent leur nom officiel, nettoyé
    "R0MUWSFPU8MPRO8K5P83": "BNP Paribas", "FR969500TJ5KRTCJQWXH": "Crédit Agricole", "O2RNE8IBXP4R0TD8PU41": "Société Générale", "FR9695005MSX1OYEMGDF": "BPCE",
    "9695000CG7B84NLR5984": "Crédit Mutuel", "96950066U5XAAIRCPA78": "La Banque Postale", "7LTWFZYICNSX8D621K86": "Deutsche Bank", "5493006QMFDDMYWIAM13": "Santander",
    "K8MS7FD7N5Z2WQ51AZ71": "BBVA", "7CUNS533WID6K7DGFI87": "CaixaBank", "549300TRUWO2CD2G5692": "UniCredit", "2W8N8UU78PMDQKZENC08": "Intesa Sanpaolo",
    "549300NYKK9MWM7GGW15": "ING", "BFXS5XCH7N0Y05NIXW11": "ABN AMRO", "DG3RU1DBUFHT4ZF9WN62": "Rabobank", "851WYGNLUQLFZBSYGB56": "Commerzbank",
    "529900HNOAA1KXQJUQ27": "DZ Bank", "529900S9YO2JHTIIDG38": "BAWAG", "PQOH26KWDF7CG10L6792": "Erste Group", "9ZHRYM6F437SQJ6OUG95": "Raiffeisen Bank Intl.",
    "6SCPQ280AIY8EP3XFW53": "Nordea", "MAES062Z21O4RZ2U7M96": "Danske Bank", "213800X3Q9LSAKRUWY91": "KBC", "A5GWLFH3KM7YV2SFQL84": "Belfius"}
# Même chose pour les autres banques, reconnues au début de leur nom officiel
DEBUTS = {"Raiffeisen-Holding": "Raiffeisen NÖ-Wien", "Raiffeisenbankengruppe": "Raiffeisen Oberösterreich", "VOLKSBANK WIEN": "Volksbank Wien", "Investeringsmaatschappij": "Argenta",
          "THE BANK OF NEW YORK": "BNY Mellon Europe", "Bank of Cyprus": "Bank of Cyprus", "ATLANTIC LUX": "Aareal Bank", "Bayerische": "BayernLB", "Citigroup": "Citigroup Europe",
          "DEUTSCHE APOTHEKER": "Apobank", "DekaBank": "DekaBank", "Deutsche Pfandbriefbank": "Deutsche Pfandbriefbank", "Erwerbsgesellschaft": "Landesbank Berlin", "Goldman": "Goldman Sachs Europe",
          "HASPA": "Haspa", "Hamburg Commercial": "Hamburg Commercial Bank", "J.P. Morgan": "J.P. Morgan Europe", "Landesbank Baden": "LBBW", "Landesbank Hessen": "Helaba", "Morgan Stanley": "Morgan Stanley Europe",
          "Münchener": "MünchenerHyp", "Norddeutsche": "Nord/LB", "State Street": "State Street Europe", "UBS": "UBS Europe", "Volkswagen": "Volkswagen Fin. Services", "Wüstenrot": "Wüstenrot",
          "Jyske": "Jyske Bank", "Nykredit": "Nykredit", "AS LHV": "LHV", "Abanca": "Abanca", "Banco de Crédito Social": "Cajamar", "Banco de Sabadell": "Sabadell", "Kuntarahoitus": "MuniFin",
          "OP Osuus": "OP Financial", "BofA": "BofA Securities Europe", "SFIL": "SFIL", "Alpha": "Alpha Bank", "Eurobank": "Eurobank", "National Bank of Greece": "National Bank of Greece", "Piraeus": "Piraeus",
          "MBH": "MBH Bank", "OTP": "OTP", "AIB": "AIB", "Bank of America": "Bank of America Europe", "Bank of Ireland": "Bank of Ireland", "Barclays": "Barclays Europe", "Citibank": "Citibank Europe",
          "BANCA MEDIOLANUM": "Mediolanum", "BANCA POPOLARE DI SONDRIO": "Popolare di Sondrio", "BANCO BPM": "Banco BPM", "BPER": "BPER", "Banca Monte": "Monte dei Paschi", "CASSA CENTRALE": "Cassa Centrale",
          "CREDITO EMILIANO": "Credem", "FINECO": "FinecoBank", "ICCREA": "Iccrea", "Mediobanca": "Mediobanca", "LGT": "LGT", "Liechtensteinische": "LLB", "Akcin": "Šiaulių bankas", "Revolut": "Revolut Europe",
          "Banque Internationale": "BIL", "Banque et Caisse": "Spuerkeess", "Akciju": "Citadele", "Bank of Valletta": "Bank of Valletta", "MDB": "MDB Group", "BNG": "BNG Bank", "Nederlandse": "NWB Bank",
          "RBS": "NatWest Europe", "de Volksbank": "de Volksbank", "DNB": "DNB", "SpareBank 1 SMN": "SpareBank 1 SMN", "SpareBank 1 S": "SpareBank 1 Sør-Norge", "Bank Polska": "Bank Pekao", "Powszechna": "PKO BP",
          "Banco Comercial": "Millennium BCP", "Caixa Geral": "Caixa Geral", "LSF NANI": "Novo Banco", "Banca Transilvania": "Banca Transilvania", "CEC": "CEC Bank", "Kommuninvest": "Kommuninvest",
          "Länsf": "Länsförsäkringar Bank", "SBAB": "SBAB", "Skandinaviska": "SEB", "Svenska": "Handelsbanken", "Swedbank": "Swedbank", "AIKGROUP": "AIK", "Nova Ljub": "NLB"}


def banques():
    m = pd.read_excel(SRC / "TR_Metadata.xlsx", sheet_name="List of Institutions", header=1).iloc[:, :4]
    m.columns = ["code_pays", "pays_en", "lei", "nom"]
    m = m[m.lei.astype(str).str.len() == 20].drop_duplicates("lei")
    m = m[~m.lei.str.startswith("xxxx")]
    court = m.nom.str.replace(r"\s+", " ", regex=True).str.strip()
    m["banque"] = m.lei.map(NOMS).fillna(court.map(lambda n: next((v for k, v in DEBUTS.items() if n.startswith(k)), n[:34])))
    m["pays"] = m.code_pays.map(PAYS_FR)
    assert m.banque.is_unique and m.pays.notna().all(), m[m.banque.duplicated(keep=False) | m.pays.isna()]
    return m[["lei", "banque", "pays", "code_pays"]]


def ecrire(d, nom):
    d.to_csv(BI / nom, index=False, encoding="utf-8")
    print(f"{nom:28s}{len(d):>8} lignes")


def main():
    telecharger()
    b = banques()
    pays = pd.read_excel(SRC / "TR_Metadata.xlsx", sheet_name="Country", header=None).iloc[2:, :3]
    pays.columns = ["pays_id", "pays_en", "iso"]
    pays = pays.dropna(subset=["pays_id"])
    pays["pays_id"] = pays.pays_id.astype(int)
    cles = ["LEI_Code", "Period"]
    connus = lambda d: d[d.LEI_Code.isin(b.lei) & d.Period.isin(PERIODES)]

    # 1. Fait banque : solvabilité, levier, résultat
    o = connus(lire("tr_oth.csv", cles + ["Item", "Amount"]))
    o = o[o.Item.isin(POSTES)]
    assert not o.duplicated(cles + ["Item"]).any()
    f = o.assign(c=o.Item.map(POSTES)).pivot(index=cles, columns="c", values="Amount")
    f["exposition_levier"] = f.exposition_levier_t.fillna(f.exposition_levier)
    f = f.drop(columns=["exposition_levier_t"])

    # 2. Qualité des prêts (FINREP) : total et portefeuilles, un poste par colonne
    c = connus(pd.read_csv(SRC / "tr_cre.csv", low_memory=False, usecols=cles + ["Item", "Portfolio", "Country", "Exposure", "Status", "Perf_Status", "NACE_codes", "Amount"]))
    c["Amount"] = pd.to_numeric(c.Amount, errors="coerce").fillna(0)
    PERF = {0: "encours", 12: "encours_stade2", 2: "encours_npl"}
    t = c[(c.Item == 2520603) & c.Perf_Status.isin(PERF)]
    f = f.join(t.assign(c="prets_" + t.Perf_Status.map(PERF)).pivot_table(index=cles, columns="c", values="Amount", aggfunc="first"))
    t = c[(c.Item == 2520613) & c.Perf_Status.isin([1, 12, 2])]
    f = f.join(t.assign(c="couv_" + t.Perf_Status.map({1: "sains", 12: "stade2", 2: "npl"})).pivot_table(index=cles, columns="c", values="Amount", aggfunc="first"))
    t = c[(c.Item == 2520623) & (c.Perf_Status == 2)].set_index(cles).Amount
    f = f.join(t[~t.index.duplicated()].rename("garanties_npl")).reset_index()
    f["rwa_autres"] = f.rwa - f[[x for x in f if x.startswith("rwa_") and x not in ("rwa_plancher", "rwa_autres")]].sum(axis=1)  # plancher de fonds propres et divers
    f.insert(1, "date", f.Period.map(PERIODES))
    f = f.rename(columns={"LEI_Code": "lei"}).drop(columns="Period")
    # Le résultat est cumulé depuis janvier : ce coefficient le ramène à l'année
    f["annualisation"] = f.date.map({"2024-09-30": 12 / 9, "2024-12-31": 1, "2025-03-31": 4, "2025-06-30": 2})
    ecrire(f.round(3), "banque_trimestre.csv")

    # 3. Portefeuilles de prêts : encours, douteux, provisions sur douteux
    t = c[c.Item.isin([2520605, 2520615]) & c.Exposure.isin(PORTEFEUILLES) & c.Perf_Status.isin([0, 1, 12, 2])]
    mesure = {(2520605, 0): "encours", (2520605, 12): "stade2", (2520605, 2): "npl", (2520615, 1): "prov_sains", (2520615, 2): "prov_npl"}
    t = t.assign(c=[mesure.get(k) for k in zip(t.Item, t.Perf_Status)]).dropna(subset="c")
    t = t.pivot_table(index=cles + ["Exposure"], columns="c", values="Amount", aggfunc="first").fillna(0).reset_index()
    t["portefeuille"], t["date"] = t.Exposure.map(PORTEFEUILLES), t.Period.map(PERIODES)
    ecrire(t.rename(columns={"LEI_Code": "lei"})[["lei", "date", "portefeuille"] + [x for x in ("encours", "stade2", "npl", "prov_sains", "prov_npl") if x in t]].round(3), "portefeuilles.csv")

    # 4. Risque de crédit réglementaire par pays de contrepartie et classe (dernier trimestre)
    u = c[(c.Period == 202506) & c.Item.isin([2520522, 2520532]) & c.Status.eq(0) & c.Exposure.isin(CLASSES)]
    u = u.assign(classe=u.Exposure.map(CLASSES), m=u.Item.map({2520522: "exposition", 2520532: "rwa"}), approche=u.Portfolio.map({1: "Standard", 2: "Modèles internes"}))
    g = u[u.Country != 0].pivot_table(index=["LEI_Code", "Country", "classe", "approche"], columns="m", values="Amount", aggfunc="sum").fillna(0).reset_index()
    iso = pays.set_index("pays_id")
    g["code_pays"] = g.Country.map(iso.iso).fillna("OT")
    g["pays_contrepartie"] = g.code_pays.map(PAYS_FR).fillna(g.Country.map(iso.pays_en))
    trad = {"United States": "États-Unis", "United Kingdom": "Royaume-Uni", "Switzerland": "Suisse", "China": "Chine", "Japan": "Japon", "Turkey": "Turquie", "Mexico": "Mexique",
            "Brazil": "Brésil", "Russian Federation": "Russie", "Poland": "Pologne"}
    g["pays_contrepartie"] = g.pays_contrepartie.replace(trad)
    ecrire(g.rename(columns={"LEI_Code": "lei"})[["lei", "code_pays", "pays_contrepartie", "classe", "approche", "exposition", "rwa"]].round(3), "credit_pays.csv")

    # 5. Prêts aux entreprises par secteur (dernier trimestre)
    n = c[(c.Period == 202506) & c.Item.isin([2521301, 2521302]) & c.NACE_codes.between(1, 19)]
    n = n.assign(c=[{(2521301, 0): "encours", (2521301, 2): "npl", (2521302, 0): "provisions"}.get(k) for k in zip(n.Item, n.Perf_Status)]).dropna(subset="c")
    n = n.pivot_table(index=["LEI_Code", "NACE_codes"], columns="c", values="Amount", aggfunc="first").fillna(0).reset_index()
    n["secteur"] = n.NACE_codes.map(lambda i: SECTEURS[int(i) - 1])
    ecrire(n.rename(columns={"LEI_Code": "lei"})[["lei", "secteur"] + [x for x in ("encours", "npl", "provisions") if x in n]].round(3), "secteurs.csv")

    # 6. Dettes souveraines par pays et échéance (dernier trimestre)
    s = lire("tr_sov.csv", cles + ["Item", "Country", "Accounting_portfolio", "Maturity", "Amount"])
    s = connus(s[(s.Item == 2520810) & (s.Period == 202506) & s.Accounting_portfolio.eq(0)])
    s["Amount"] = pd.to_numeric(s.Amount, errors="coerce").fillna(0)
    detail = s[(s.Country != 0) & s.Maturity.isin(MATURITES)]
    tot = s[(s.Country != 0) & (s.Maturity == 8)].groupby("LEI_Code").Amount.sum()
    ecart = (detail.groupby("LEI_Code").Amount.sum() - tot).abs().div(tot.where(tot > 0)).max()
    print(f"Souverains : écart maximal échéances / total {ecart:.4%}")
    detail = detail[detail.Amount.abs() > 0]
    detail = detail.assign(emetteur=detail.Country.map(iso.iso).map(PAYS_FR).fillna(detail.Country.map(iso.pays_en)).replace(trad), echeance=detail.Maturity.map(MATURITES))
    detail["emetteur"] = detail.emetteur.replace({"Africa": "Afrique", "Other": "Autres", "Other Central and eastern Europe countries non EEA": "Autres pays d'Europe de l'Est", "Other advanced economies non EEA": "Autres pays avancés",
                                                  "Latin America and the Caribbean": "Amérique latine et Caraïbes", "Middle East": "Moyen-Orient", "Australia": "Australie"})
    ecrire(detail.rename(columns={"LEI_Code": "lei", "Maturity": "ordre_echeance", "Amount": "montant"})[["lei", "emetteur", "ordre_echeance", "echeance", "montant"]].round(3), "souverains.csv")
    ecrire(b[b.lei.isin(f.lei)], "banques.csv")

    controler(f, b, t, n, u, g)


def controler(f, b, t, n, u, g):
    d = f[f.date == "2025-06-30"].merge(b, on="lei")
    comp = d[["rwa_credit", "rwa_contrepartie", "rwa_cva", "rwa_titrisation", "rwa_marche", "rwa_operationnel"]].sum(axis=1)
    print("Banques :", len(d), "| CET1 agrégé", round(d.cet1.sum() / d.rwa.sum(), 4), "| levier", round(d.tier1_levier.sum() / d.exposition_levier.sum(), 4),
          "| NPL", round(d.prets_encours_npl.sum() / d.prets_encours.sum(), 4), "| stade 2", round(d.prets_encours_stade2.sum() / d.prets_encours.sum(), 4),
          "| couverture", round(d.couv_npl.sum() / d.prets_encours_npl.sum(), 4), "| part des RWA expliquée", round(comp.sum() / d.rwa.sum(), 4))
    r = d[d.resultat_net.notna() & d.capitaux_propres.notna()]
    print("ROE annualisé", round((r.resultat_net * r.annualisation).sum() / r.capitaux_propres.sum(), 4), "| coefficient d'exploitation", round((r.frais_admin + r.amortissements).sum() / r.pnb.sum(), 4))
    print("Expositions par pays / total :", round(g.exposition.sum() / u[(u.Country == 0) & (u.Item == 2520522)].Amount.sum(), 4))
    fr = d[d.code_pays == "FR"].assign(cet1_r=lambda x: x.cet1 / x.rwa, npl=lambda x: x.prets_encours_npl / x.prets_encours)
    print(fr[["banque", "cet1_r", "npl", "rwa"]].round(4).to_string(index=False))
    assert 0.97 < comp.sum() / d.rwa.sum() <= 1.0 and (d.rwa_autres > -1).all()
    assert (d.cet1 / d.rwa).between(.05, 5).all()  # Kommuninvest, financeur public suédois, dépasse 300 %


if __name__ == "__main__":
    main()


