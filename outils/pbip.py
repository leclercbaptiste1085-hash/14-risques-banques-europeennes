"""Petit générateur de projets Power BI (format PBIP : TMDL + PBIR) à partir d'une description Python.

Un rapport = un modèle (tables CSV, tables calculées, curseurs, mesures, relations) et des pages posées sur la même grille :
colonne de navigation à gauche, titre et message en haut, rangée d'indicateurs, puis graphiques.
"""
import json
import re
import shutil
import uuid
from pathlib import Path

ICI = Path(__file__).parent
BASE = ICI / "base"  # réglages et thème de base fournis par Power BI Desktop
SCH = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/"
MARINE, ENCRE, DOUX, FOND, TRAIT = "#14243D", "#191919", "#5B6472", "#F4F6F9", "#DDE2EA"
SERIES = ["#257DE0", "#F47230", "#00B894", "#F2A600", "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647"]  # palette vérifiée daltonisme
BON, ALERTE, MAUVAIS, NEUTRE = "#006C10", "#B25E00", "#C42B2C", "#8A94A6"
TYPES = {"text": ("string", "type text"), "int": ("int64", "Int64.Type"), "num": ("double", "type number"), "date": ("dateTime", "type date")}
RAIL, GX, GW = 196, 212, 1052  # largeur du rail, début et largeur de la zone utile (page 1280 x 720)


def tag(*x):
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "/".join(map(str, x))))


def q(n):
    return n if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", n) else "'" + n.replace("'", "''") + "'"


def L(v):
    v = ("true" if v else "false") if isinstance(v, bool) else f"{v}D" if isinstance(v, (int, float)) else v if v.startswith("§") else "'" + v.replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": v.lstrip("§")}}}


def coul(c):
    return {"solid": {"color": champ(c)[0] if c.startswith("[") else L(c)}}


def champ(ref):
    """'[Mesure]' ou 'Table[Colonne]' -> (expression, référence, nom)."""
    t, c = re.fullmatch(r"(.*?)\[(.*)\]", ref).groups()
    genre, t = ("Measure", "Mesures") if not t else ("Column", t)
    f = {genre: {"Expression": {"SourceRef": {"Entity": t}}, "Property": c}}
    return {"expr": f}, f"{t}.{c}", c


def texte(v):
    return champ(v)[0] if v.startswith("[") and v.endswith("]") else L(v)


class Page:
    def __init__(s, nom, titre, message, cachee=False, genre=None, taille=(1280, 720)):
        s.nom, s.titre, s.message, s.cachee, s.genre, s.taille, s.visuels, s.extra, s.libres = nom, titre, message, cachee, genre, taille, [], {}, []

    def ajouter(s, genre, x, y, w, h, roles=None, titre=None, sous=None, objets=None, cadre=None, tri=None, alt=None, noms=None, nu=False, sync=None, brut=None, info=None, libre=None):
        n = len(s.visuels) + 1
        v = {"visualType": genre}
        if roles:
            etat = {}
            for r, refs in roles.items():
                proj = []
                for i, ref in enumerate([refs] if isinstance(refs, str) else refs):
                    e, qr, c = champ(ref)
                    p = {"field": e["expr"], "queryRef": qr, "nativeQueryRef": c}
                    if noms and ref in noms or not ref.startswith("["):
                        p["displayName"] = (noms or {}).get(ref, {"pole": "Pôle", "libelle": "Variable", "metier": "Métier", "methode": "Méthode", "annee": "Année", "etape": "Étape", "societe": "Société", "activite": "Activité", "echeance": "Échéance"}.get(c, c[0].upper() + c[1:].replace("_", " ")))
                    if "[" in ref[1:] and r in ("Category", "Rows", "Series", "Group", "Columns") or genre == "slicer":
                        p["active"] = i == 0 or bool((brut or {}).get("deplier"))
                    proj.append(p)
                etat[r] = {"projections": proj}
            v["query"] = {"queryState": etat}
            if tri:
                ref, sens = tri
                v["query"]["sortDefinition"] = {"sort": [{"field": champ(ref)[0]["expr"], "direction": sens}], "isDefaultSort": False}
        v["objects"] = {k: [b if "properties" in b else {"properties": b} for b in (o if isinstance(o, list) else [o])] for k, o in (objets or {}).items()}
        c = {}
        c["title"] = [{"properties": {"show": L(bool(titre)), **({"text": texte(titre)} if titre else {})}}]
        c["subTitle"] = [{"properties": {"show": L(bool(sous)), **({"text": texte(sous)} if sous else {})}}]
        if nu:
            c["background"], c["border"], c["dropShadow"] = [{"properties": {"show": L(False)}}], [{"properties": {"show": L(False)}}], [{"properties": {"show": L(False)}}]
            c["padding"] = [{"properties": {k: L(0) for k in ("top", "bottom", "left", "right")}}]
        t = alt or " ".join(z for z in (titre, sous) if z and not z.startswith("["))
        c["general"] = [{"properties": {"altText": L(t.replace("'", "’"))}}] if t or genre in ("shape",) else []
        if info:
            c["visualTooltip"] = [{"properties": {"show": L(True), "type": L("Canvas"), "section": L(info)}}]
        for k, o in (cadre or {}).items():
            if k in c and c[k]:
                c[k][0]["properties"].update(o)
            else:
                c[k] = [{"properties": o}]
        v["visualContainerObjects"] = {k: o for k, o in c.items() if o}
        v["drillFilterOtherVisuals"] = True
        if sync:
            v["syncGroup"] = {"groupName": sync, "fieldChanges": True, "filterChanges": True}
        d = {"$schema": SCH + "visualContainer/2.14.0/schema.json", "name": f"{s.nom}_{n:02d}", "position": {"x": x, "y": y, "z": n * 1000, "height": h, "width": w, "tabOrder": n * 1000}, "visual": v}
        if (brut or {}).pop("deplier", 0):  # matrice ouverte jusqu'au dernier niveau
            t, col = re.fullmatch(r"(.*?)\[(.*)\]", roles["Rows"][0]).groups()
            v["expansionStates"] = [{"roles": ["Rows"], "levels": [{"queryRefs": [f"{t}.{col}"], "isCollapsed": False, "isPinned": True}, {"queryRefs": [champ(roles["Rows"][1])[1]], "isCollapsed": True, "isPinned": True}], "root": {}}]
        d.update(brut or {})
        if libre:
            s.libres += [(f, d) for f in ([libre] if isinstance(libre, str) else libre)]
        s.visuels.append(d)
        return d

    # --- briques ---------------------------------------------------------------------------------------------
    def kpis(s, cartes, y=78, h=94, x=GX, w=GW, gap=12):
        """cartes = [(libellé, mesure, commentaire texte ou mesure, couleur éventuelle)]"""
        l = (w - gap * (len(cartes) - 1)) / len(cartes)
        for i, c in enumerate(cartes):
            lib, m, com, cc = (*c, None)[:4]
            s.ajouter("cardVisual", round(x + i * (l + gap)), y, round(l), h, {"Data": m}, lib, com, {
                "value": [{"properties": {"fontSize": L(18), "labelDisplayUnits": L(1), "fontColor": coul(cc or MARINE), "horizontalAlignment": L("left")}, "selector": {"id": "default"}}],
                "label": [{"properties": {"show": L(False)}, "selector": {"id": "default"}}],
                "padding": [{"properties": {"paddingSelection": L("Custom"), "paddingUniform": L("§0L"), "leftMargin": L("§0L"), "rightMargin": L("§0L"), "topMargin": L("§0L"), "bottomMargin": L("§0L")}, "selector": {"id": "default"}}],
                "outline": [{"properties": {"show": L(False)}, "selector": {"id": "default"}}],
                "accentBar": [{"properties": {"show": L(False)}, "selector": {"id": "default"}}],
                "layout": {"paddingUniform": L("§0L"), "cellPadding": L("§0L")}},
                cadre={"title": {"fontSize": L(10), "fontColor": coul(DOUX), "bold": L(False), "titleWrap": L(False)}, "subTitle": {"fontSize": L(9), "fontColor": coul(DOUX), "titleWrap": L(False)},
                       "padding": {"top": L(6), "bottom": L(0), "left": L(12), "right": L(8)}}, alt=lib)

    def barres(s, x, y, w, h, cat, vals, titre, sous=None, serie=None, horizontal=True, empile=False, pct=False, tri=None, couleur=None, axe=False, etiq=True, unite=1, objets=None, zoom=None, **k):
        sens = "Bar" if horizontal else "Column"
        genre = f"hundredPercentStacked{sens}Chart" if pct else f"{sens.lower()}Chart" if empile else f"clustered{sens}Chart"
        vals = [vals] if isinstance(vals, str) else vals
        o = {"labels": {"show": L(etiq), "labelDisplayUnits": L(unite), "fontSize": L(9)},
             "valueAxis": {"show": L(axe), "showAxisTitle": L(False), "gridlineShow": L(axe), "labelDisplayUnits": L(unite)},
             "categoryAxis": {"axisType": L("Categorical"), "showAxisTitle": L(False), "fontSize": L(9), "innerPadding": L(22), **({"maxMarginFactor": L(42)} if horizontal else {})},
             "legend": {"show": L(bool(serie) or len(vals) > 1), "position": L("Top"), "showTitle": L(False), "fontSize": L(9)}}
        if couleur:
            o["dataPoint"] = [{"properties": {"fill": coul(couleur)}, **({"selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}} if couleur.startswith("[") else {})}]
        for c, b in (objets or {}).items():
            o[c] = {**o[c], **b} if isinstance(o.get(c), dict) and isinstance(b, dict) else b
        return s.ajouter(genre, x, y, w, h, {"Category": cat, "Y": vals, **({"Series": serie} if serie else {})}, titre, sous, o, tri=tri or ((vals[0], "Descending") if horizontal and not empile else None), **k)

    def courbes(s, x, y, w, h, cat, vals, titre, sous=None, serie=None, tri=None, unite=1, etiq=False, objets=None, **k):
        vals = [vals] if isinstance(vals, str) else vals
        o = {"labels": {"show": L(etiq), "labelDisplayUnits": L(unite), "fontSize": L(9)}, "lineStyles": {"strokeWidth": L(2), "lineChartType": L("linear"), "showMarker": L(True), "markerSize": L(6)},
             "valueAxis": {"showAxisTitle": L(False), "labelDisplayUnits": L(unite), "fontSize": L(9)}, "categoryAxis": {"axisType": L("Categorical"), "showAxisTitle": L(False), "fontSize": L(9)},
             "legend": {"show": L(bool(serie) or len(vals) > 1), "position": L("Top"), "showTitle": L(False), "fontSize": L(9)}}
        for c, b in (objets or {}).items():
            o[c] = {**o[c], **b} if isinstance(o.get(c), dict) and isinstance(b, dict) else b
        return s.ajouter("lineChart", x, y, w, h, {"Category": cat, "Y": vals, **({"Series": serie} if serie else {})}, titre, sous, o, tri=tri or (cat, "Ascending"), **k)

    def cascade(s, x, y, w, h, cat, val, titre, sous=None, hausse=BON, baisse=MAUVAIS, tri=None, objets=None, **k):
        return s.ajouter("waterfallChart", x, y, w, h, {"Category": cat, "Y": val}, titre, sous, {
            "labels": {"show": L(True), "labelDisplayUnits": L(1), "fontSize": L(9)}, "legend": {"show": L(False)}, "valueAxis": {"show": L(False), "gridlineShow": L(False), "showAxisTitle": L(False)},
            "categoryAxis": {"showAxisTitle": L(False), "fontSize": L(9)}, "sentimentColors": {"increaseFill": coul(hausse), "decreaseFill": coul(baisse), "totalFill": coul(MARINE)}, **(objets or {})}, tri=tri or (cat, "Ascending"), **k)

    def nuage(s, x, y, w, h, cat, vx, vy, titre, sous=None, taille=None, serie=None, objets=None, etiq=True, nx="", ny="", **k):
        o = {"categoryLabels": {"show": L(etiq), "fontSize": L(9)}, "bubbles": {"bubbleSize": L(-10)}, "legend": {"show": L(bool(serie)), "position": L("Top"), "showTitle": L(False)},
             "categoryAxis": {"showAxisTitle": L(True), "axisTitle": L(nx), "titleText": L(nx), "fontSize": L(9), "labelDisplayUnits": L(1)}, "valueAxis": {"showAxisTitle": L(True), "axisTitle": L(ny), "titleText": L(ny), "fontSize": L(9), "labelDisplayUnits": L(1)}}
        for c, b in (objets or {}).items():
            o[c] = {**o[c], **b} if isinstance(o.get(c), dict) and isinstance(b, dict) else b
        return s.ajouter("scatterChart", x, y, w, h, {"Category": cat, "X": vx, "Y": vy, **({"Size": taille} if taille else {}), **({"Series": serie} if serie else {})}, titre, sous, o, **k)

    def matrice(s, x, y, w, h, lignes, vals, titre, sous=None, colonnes=None, fonds=None, encres=None, barres=None, noms=None, tri=None, total=True, taille=10, **k):
        """fonds / encres = {mesure affichée: mesure qui renvoie une couleur} ; barres = {mesure: couleur}"""
        lignes = [lignes] if isinstance(lignes, str) else lignes
        fmt = []
        for d, prop in ((fonds, "backColor"), (encres, "fontColor")):
            for m, c in (d or {}).items():
                fmt.append({"properties": {prop: coul(c)}, "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": champ(m)[1]}})
        o = {"grid": {"textSize": L(taille), "rowPadding": L(4), "gridHorizontalColor": coul("#E7EAF0"), "gridVertical": L(False)}, "columnHeaders": {"alignment": L("Right"), "wordWrap": L(True), "fontSize": L(taille), "autoSizeColumnWidth": L(True)},
             "subTotals": {"rowSubtotals": L(total), "columnSubtotals": L(False)}, "rowHeaders": {"showExpandCollapseButtons": L(len(lignes) > 1), "fontSize": L(taille)}, "values": [{"properties": {"fontSize": L(taille)}}] + fmt}
        if barres:
            o["columnFormatting"] = [{"properties": {"dataBars": {"positiveColor": coul(c), "negativeColor": coul(MAUVAIS), "axisColor": coul(TRAIT), "reverseDirection": L(False), "hideText": L(False)}}, "selector": {"metadata": champ(m)[1]}} for m, c in barres.items()]
        return s.ajouter("pivotTable", x, y, w, h, {"Rows": lignes, **({"Columns": colonnes} if colonnes else {}), "Values": vals}, titre, sous, o, noms=noms, tri=tri, **k)

    def segment(s, x, y, w, h, col, titre, mode="Dropdown", unique=False, defaut=None, sombre=False, sync=None):
        enc = "#FFFFFF" if sombre else ENCRE
        o = {"data": {"mode": L(mode)}, "header": {"show": L(False)}, "selection": {"singleSelect": L(unique), "strictSingleSelect": L(unique and defaut is not None), "selectAllCheckboxEnabled": L(not unique)}, "items": {"textSize": L(9), "fontColor": coul(ENCRE), "background": coul("#FFFFFF")}, "general": {}}
        if mode == "Tuiles":
            o["data"], o["general"] = {"mode": L("Basic")}, {"orientation": L("§1D")}
        if defaut is not None:
            t, c = re.fullmatch(r"(.*?)\[(.*)\]", col).groups()
            col_e = {"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": c}}
            lit = L(defaut)["expr"]
            cond = {"In": {"Expressions": [col_e], "Values": [[lit]]}}
            o["general"]["filter"] = {"filter": {"Version": 2, "From": [{"Name": "t", "Entity": t, "Type": 0}], "Where": [{"Condition": cond}]}}
        o = {k: v for k, v in o.items() if v}
        return s.ajouter("slicer", x, y, w, h, {"Values": col}, titre, None, o, cadre={"title": {"fontSize": L(9), "fontColor": coul(enc if sombre else DOUX), "bold": L(False)}, "background": {"show": L(not sombre)}, "border": {"show": L(not sombre)}, "dropShadow": {"show": L(False)},
                                                                                     "padding": {"top": L(4 if not sombre else 0), "bottom": L(2), "left": L(8 if not sombre else 0), "right": L(8 if not sombre else 0)}}, sync=sync, alt="Filtre " + titre)

    def reglages(s, liste, y=74, h=70, x=GX, w=GW, gap=12):
        """Rangée de curseurs : [(nom du curseur, valeur par défaut)]"""
        l = (w - gap * (len(liste) - 1)) / len(liste)
        for i, (n, d) in enumerate(liste):
            s.segment(round(x + i * (l + gap)), y, round(l), h, f"{n}[{n}]", n, unique=True, defaut=d, sync=n)

    def note(s, x, y, w, h, paragraphes, taille=10, titre=None, nu=False):
        """paragraphes = liste de chaînes ; **mot** met en gras."""
        P = []
        for p in paragraphes:
            runs = [{"value": m.strip("*") if m.startswith("**") else m, "textStyle": {"fontSize": f"{taille}pt", "color": ENCRE, **({"fontWeight": "bold"} if m.startswith("**") else {})}} for m in re.split(r"(\*\*.+?\*\*)", p) if m]
            P.append({"textRuns": runs})
        return s.ajouter("textbox", x, y, w, h, None, titre, None, {"general": {"paragraphs": P}}, nu=nu, alt=titre or re.sub(r"\*", "", paragraphes[0])[:200])


class Rapport:
    def __init__(s, projet, nom, titre, culture="fr-FR"):
        s.racine, s.nom, s.titre = Path(projet) / "powerbi", nom, titre
        s.tables, s.mes, s.rels, s.roles, s.pages, s.filtres = [], [], [], [], [], []

    def csv(s, nom, fichier, cols, tris=None, formats=None, calculs=None):
        """cols = {colonne: type} ; un '-' devant le type masque la colonne ; calculs = {colonne: (dax, type)}"""
        tris, formats, t = tris or {}, formats or {}, [f"table {q(nom)}", f"\tlineageTag: {tag(s.nom, nom)}", ""]
        for c, ty in cols.items():
            cache, ty = ty.startswith("-"), ty.lstrip("-")
            t += [f"\tcolumn {q(c)}", f"\t\tdataType: {TYPES[ty][0]}"] + (["\t\tisHidden"] if cache or ty == "num" else []) + ([f"\t\tformatString: {formats.get(c, 'dd/mm/yyyy')}"] if ty == "date" or c in formats else [])
            t += [f"\t\tlineageTag: {tag(s.nom, nom, c)}", "\t\tsummarizeBy: none", f"\t\tsourceColumn: {c}"] + ([f"\t\tsortByColumn: {q(tris[c])}"] if c in tris else []) + [""]
        for c, (dax, ty) in (calculs or {}).items():
            t += [f"\tcolumn {q(c)} = {dax}", f"\t\tdataType: {TYPES[ty][0]}", f"\t\tlineageTag: {tag(s.nom, nom, c)}", "\t\tsummarizeBy: none"] + ([f"\t\tsortByColumn: {q(tris[c])}"] if c in tris else []) + [""]
        tc = ", ".join(f'{{"{c}", {TYPES[ty.lstrip("-")][1]}}}' for c, ty in cols.items())
        ent = (s.racine / "donnees" / fichier).read_text(encoding="utf-8").split("\n")[0].strip().split(",")
        assert ent == list(cols), (fichier, ent, list(cols))
        t += [f"\tpartition {q(nom)} = m", "\t\tmode: import", "\t\tsource =", "\t\t\t\tlet",
              f'\t\t\t\t    Source = Csv.Document(File.Contents(Dossier & "{fichier}"), [Delimiter = ",", Columns = {len(cols)}, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),',
              "\t\t\t\t    Entetes = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),", f'\t\t\t\t    Types = Table.TransformColumnTypes(Entetes, {{{tc}}}, "en-US")', "\t\t\t\tin", "\t\t\t\t    Types", ""]
        s.tables.append((nom, "\n".join(t)))

    def types(s, fichier, *t):
        """Types des premières colonnes, « num » pour toutes les suivantes."""
        return {c: t[i] if i < len(t) else "num" for i, c in enumerate((s.racine / "donnees" / fichier).read_text(encoding="utf-8").split("\n")[0].strip().split(","))}

    def groupe(s, nom, col, elements, precedence=10):
        """Groupe de calcul : elements = [(libellé, expression DAX)]"""
        t = [f"table {q(nom)}", f"\tlineageTag: {tag(s.nom, nom)}", "", "\tcalculationGroup", f"\t\tprecedence: {precedence}", ""]
        for i, (n, dax) in enumerate(elements):
            t += [f"\t\tcalculationItem {q(n)} ="] + ["\t\t\t\t" + l for l in dax.strip().split("\n")] + [f"\t\t\tordinal: {i}", ""]
        t += [f"\tcolumn {q(col)}", "\t\tdataType: string", f"\t\tlineageTag: {tag(s.nom, nom, col)}", "\t\tsummarizeBy: none", "\t\tsourceColumn: Name", "\t\tsortByColumn: Ordre", "",
              "\tcolumn Ordre", "\t\tdataType: int64", "\t\tisHidden", f"\t\tlineageTag: {tag(s.nom, nom, 'o')}", "\t\tsummarizeBy: none", "\t\tsourceColumn: Ordinal", "", f"\tpartition {q('Partition ' + nom)} = calculationGroup", "\t\tmode: import", ""]
        s.tables.append((nom, "\n".join(t)))

    def calc(s, nom, dax, cols, tris=None, formats=None, cachee=False, extra="", dates=None):
        """Table calculée ; cols = {colonne: type}"""
        tris, formats, t = tris or {}, formats or {}, [f"table {q(nom)}"] + (["\tisHidden"] if cachee else []) + [f"\tlineageTag: {tag(s.nom, nom)}"] + (["\tdataCategory: Time"] if dates else []) + [""]
        for c, ty in cols.items():
            cache, ty = ty.startswith("-"), ty.lstrip("-")
            t += [f"\tcolumn {q(c)}", f"\t\tdataType: {TYPES[ty][0]}"] + (["\t\tisHidden"] if cache else []) + (["\t\tisKey"] if c == dates else []) + ([f"\t\tformatString: {formats[c]}"] if c in formats else []) + [f"\t\tlineageTag: {tag(s.nom, nom, c)}", "\t\tsummarizeBy: none", f"\t\tsourceColumn: [{c}]"] + ([f"\t\tsortByColumn: {q(tris[c])}"] if c in tris else []) + ([extra] if extra else []) + [""]
        corps = "\n".join("\t\t\t\t" + l for l in dax.strip().split("\n"))
        t += [f"\tpartition {q(nom)} = calculated", "\t\tmode: import", "\t\tsource =", corps, ""]
        s.tables.append((nom, "\n".join(t)))

    def liste(s, nom, col, valeurs, ordre="Ordre"):
        """Table déconnectée d'une liste ordonnée : sert d'axe ou de sélecteur."""
        l = ", ".join("{ %d, \"%s\" }" % (i, v) for i, v in enumerate(valeurs, 1))
        s.calc(nom, f'DATATABLE ( "{ordre}", INTEGER, "{col}", STRING, {{ {l} }} )', {ordre: "-int", col: "text"}, {col: ordre})

    def curseur(s, nom, debut, fin, pas, defaut, fmt="0.0"):
        s.calc(nom, f'SELECTCOLUMNS ( GENERATESERIES ( {debut}, {fin}, {pas} ), "{nom}", [Value] )', {nom: "num"}, formats={nom: fmt}, extra='\t\textendedProperty ParameterMetadata =\n\t\t\t\t{\n\t\t\t\t  "version": 0\n\t\t\t\t}')
        s.mesure(f"{nom} choisi", f"SELECTEDVALUE ( {q(nom) if ' ' in nom else nom}[{nom}], {defaut} )", fmt, "0. Curseurs", f"Valeur du curseur « {nom} », {defaut} par défaut.")

    def mesure(s, nom, dax, fmt=None, dossier="Divers", desc=""):
        s.mes.append((nom, dax.strip("\n"), fmt, dossier, desc))

    def rel(s, de, vers, actif=True, deux_sens=False):
        s.rels.append((de, vers, actif, deux_sens))

    def role(s, nom, table, filtre, desc=""):
        s.roles.append((nom, table, filtre, desc))

    def page(s, *a, **k):
        s.pages.append(Page(*a, **k))
        return s.pages[-1]

    def rail(s, filtres):
        """Navigation et filtres communs : filtres = [(colonne, titre, options)]"""
        s.filtres = filtres

    def _habiller(s, p, visibles):
        corps, p.visuels = p.visuels, []
        p.ajouter("shape", 0, 0, RAIL, 720, None, None, None, {"shape": {"tileShape": L("rectangle")}, "fill": [{"properties": {"show": L(True)}}, {"properties": {"fillColor": coul(MARINE), "transparency": L(0)}, "selector": {"id": "default"}}], "outline": {"show": L(False)}}, nu=True)
        p.ajouter("textbox", 14, 8, RAIL - 24, 76, None, None, None, {"general": {"paragraphs": [{"textRuns": [{"value": s.titre, "textStyle": {"fontSize": "13pt", "color": "#FFFFFF", "fontWeight": "bold"}}]}]}}, nu=True, alt=s.titre)
        y = 84
        for v in visibles:
            ici = v is p
            p.ajouter("actionButton", 0, y, RAIL, 34, None, None, None, {
                "icon": [{"properties": {"show": L(False)}}], "outline": [{"properties": {"show": L(False)}}],
                "text": [{"properties": {"show": L(True)}}, {"properties": {"text": L(v.titre), "fontColor": coul("#FFFFFF" if ici else "#C3CCDA"), "fontSize": L(10), "bold": L(ici), "horizontalAlignment": L("left"), "leftMargin": L(14)}, "selector": {"id": "default"}},
                         {"properties": {"text": L(v.titre), "fontColor": coul("#FFFFFF"), "fontSize": L(10), "horizontalAlignment": L("left"), "leftMargin": L(14)}, "selector": {"id": "hover"}}],
                "fill": [{"properties": {"show": L(True)}}, {"properties": {"fillColor": coul("#257DE0" if ici else MARINE), "transparency": L(0)}, "selector": {"id": "default"}}, {"properties": {"fillColor": coul("#2C4266"), "transparency": L(0)}, "selector": {"id": "hover"}}]},
                nu=True, alt="Aller à la page " + v.titre, cadre={"visualLink": {"show": L(True), "type": L("PageNavigation"), "navigationSection": L(v.nom), "tooltip": L(v.titre)}}, brut={"howCreated": "InsertVisualButton"})
            y += 36
        y = 720 - 66 * len(s.filtres) - 8
        for col, titre, opt in s.filtres:
            if titre not in p.extra.get("sans", ()):
                p.segment(14, y, RAIL - 28, 64, col, titre, sombre=True, sync=titre, **opt)
            y += 66
        p.ajouter("textbox", GX, 10, GW, 60, None, p.titre, p.message, {"general": {"paragraphs": [{"textRuns": [{"value": ""}]}]}}, nu=True, cadre={"title": {"fontSize": L(18), "bold": L(True), "fontColor": coul(MARINE)}, "subTitle": {"fontSize": L(11), "fontColor": coul(DOUX), "titleWrap": L(True)}})
        for v in corps:
            n = len(p.visuels) + 1
            v["name"], v["position"]["z"], v["position"]["tabOrder"] = f"{p.nom}_{n:02d}", n * 1000, n * 1000
            p.visuels.append(v)

    def theme(s):
        base = {"fontFamily": "Segoe UI"}
        return {"name": "Finance", "dataColors": SERIES, "background": "#FFFFFF", "foreground": ENCRE, "tableAccent": MARINE, "good": BON, "neutral": NEUTRE, "bad": MAUVAIS, "maximum": "#1757AC", "center": "#E8EBF0", "minimum": "#CCE3FD",
                "textClasses": {"callout": {"fontSize": 20, "fontFace": "Segoe UI Semibold", "color": MARINE}, "title": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": ENCRE}, "header": {"fontSize": 10, "fontFace": "Segoe UI Semibold", "color": ENCRE}, "label": {"fontSize": 9, "fontFace": "Segoe UI", "color": DOUX}},
                "visualStyles": {"page": {"*": {"background": [{"color": {"solid": {"color": FOND}}, "transparency": 0}], "outspace": [{"color": {"solid": {"color": FOND}}, "transparency": 0}]}},
                                 "*": {"*": {"background": [{"show": True, "color": {"solid": {"color": "#FFFFFF"}}, "transparency": 0}], "border": [{"show": True, "color": {"solid": {"color": TRAIT}}, "radius": 8}], "dropShadow": [{"show": False}],
                                             "title": [{"titleWrap": True, "fontSize": 11}], "subTitle": [{"titleWrap": True, "fontSize": 9, "fontColor": {"solid": {"color": DOUX}}}], "visualHeader": [{"show": True}], "padding": [{"top": 8, "bottom": 6, "left": 12, "right": 10}]}},
                                 "pivotTable": {"*": {"columnHeaders": [{"fontColor": {"solid": {"color": MARINE}}, "bold": True}], "values": [{"backColorPrimary": {"solid": {"color": "#FFFFFF"}}, "backColorSecondary": {"solid": {"color": "#FFFFFF"}}}]}}}}

    def ecrire(s):
        for g in (".Report", ".SemanticModel"):
            shutil.rmtree(s.racine / (s.nom + g), ignore_errors=True)
        sm, rp = s.racine / f"{s.nom}.SemanticModel", s.racine / f"{s.nom}.Report"
        d = sm / "definition"
        (d / "tables").mkdir(parents=True)

        def w(f, x):
            f.parent.mkdir(parents=True, exist_ok=True)
            f.write_text(x if isinstance(x, str) else json.dumps(x, ensure_ascii=False, indent=2), encoding="utf-8", newline="\n")
        # modèle
        t = ["table Mesures", f"\tlineageTag: {tag(s.nom, 'Mesures')}", ""]
        assert len({m[0] for m in s.mes}) == len(s.mes), "mesure en double"
        for nom, dax, fmt, dos, desc in s.mes:
            t += [f"\t/// {desc}"] if desc else []
            corps = dax.split("\n")
            t += [f"\tmeasure {q(nom)} = {corps[0]}"] if len(corps) == 1 else [f"\tmeasure {q(nom)} ="] + ["\t\t\t" + l for l in corps]
            t += ([f"\t\tformatString: {fmt}"] if fmt else []) + [f"\t\tdisplayFolder: {dos}", f"\t\tlineageTag: {tag(s.nom, 'm', nom)}", ""]
        t += ["\tcolumn Clé", "\t\tdataType: int64", "\t\tisHidden", f"\t\tlineageTag: {tag(s.nom, 'cle')}", "\t\tsummarizeBy: none", "\t\tsourceColumn: [Value]", "", "\tpartition Mesures = calculated", "\t\tmode: import", "\t\tsource = { 1 }", ""]
        tables = [("Mesures", "\n".join(t))] + s.tables
        for n, x in tables:
            w(d / "tables" / f"{n}.tmdl", x)
        w(d / "database.tmdl", "database\n\tcompatibilityLevel: 1606\n")
        chemin = str((s.racine / "donnees").resolve()) + "\\"
        w(d / "expressions.tmdl", f'expression Dossier = "{chemin}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n\tlineageTag: {tag(s.nom, "Dossier")}\n\n\tannotation PBI_ResultType = Text\n')
        w(d / "model.tmdl", "model Model\n\tculture: fr-FR\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n\tdiscourageImplicitMeasures\n\tsourceQueryCulture: fr-FR\n\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\nannotation __PBI_TimeIntelligenceEnabled = 0\n\nannotation PBI_ProTooling = [\"DevMode\"]\n\n" + "\n".join(f"ref table {q(n)}" for n, _ in tables) + "\n" + "".join(f"\nref role {q(r[0])}" for r in s.roles) + "\n")
        ref = lambda z: "{}.{}".format(*(q(k) for k in re.fullmatch(r"(.*?)\[(.*)\]", z).groups()))
        if s.rels:
            w(d / "relationships.tmdl", "\n".join(f"relationship {tag(s.nom, a, b)}\n" + ("" if act else "\tisActive: false\n") + ("\tcrossFilteringBehavior: bothDirections\n" if ds else "") + f"\tfromColumn: {ref(a)}\n\ttoColumn: {ref(b)}\n" for a, b, act, ds in s.rels))
        for n, ta, f, desc in s.roles:
            w(d / "roles" / f"{n}.tmdl", (f"/// {desc}\n" if desc else "") + f"role {q(n)}\n\tmodelPermission: read\n\n\ttablePermission {q(ta)} = {f}\n")
        plat = lambda ty: {"$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json", "metadata": {"type": ty, "displayName": s.nom}, "config": {"version": "2.0", "logicalId": tag(s.nom, ty)}}
        w(sm / ".platform", plat("SemanticModel")); w(sm / "definition.pbism", {"version": "4.2", "settings": {}})
        # rapport
        w(rp / ".platform", plat("Report")); w(rp / "definition.pbir", {"version": "4.0", "datasetReference": {"byPath": {"path": f"../{s.nom}.SemanticModel"}}})
        rep = json.loads((BASE / "report.json").read_text(encoding="utf-8"))
        w(rp / "definition/report.json", rep); w(rp / "definition/version.json", (BASE / "version.json").read_text(encoding="utf-8"))
        w(rp / "StaticResources/RegisteredResources/Finance.json", s.theme())
        cible = rp / "StaticResources/SharedResources/BaseThemes"; cible.mkdir(parents=True)
        for f in (BASE / "BaseThemes").iterdir():
            shutil.copy(f, cible)
        vis = [p for p in s.pages if not p.cachee and not p.genre]
        for p in s.pages:
            if p.genre != "Tooltip":
                s._habiller(p, vis)
            pj = {"$schema": SCH + "page/2.1.0/schema.json", "name": p.nom, "displayName": p.titre, "displayOption": "FitToPage", "height": p.taille[1], "width": p.taille[0]}
            if p.genre == "Tooltip":
                pj["type"], pj["displayOption"] = "Tooltip", "ActualSize"
            if p.genre and p.genre.startswith("Extraction:"):
                e, _, c = champ(p.genre.split(":", 1)[1])
                fn, pn = "Filtre" + tag(p.nom)[:8], "Param" + tag(p.nom)[:8]
                pj["pageBinding"] = {"name": "Lien" + tag(p.nom)[:8], "type": "Drillthrough", "referenceScope": "Default", "parameters": [{"name": pn, "boundFilter": fn, "fieldExpr": e["expr"]}]}
                pj["filterConfig"] = {"filters": [{"name": fn, "field": e["expr"], "type": "Categorical", "howCreated": "Drillthrough"}]}
            if p.libres:
                src = {v["visual"]["visualContainerObjects"]["general"][0]["properties"]["altText"]["expr"]["Literal"]["Value"].strip("'"): v["name"] for v in p.visuels if v["visual"]["visualType"] == "slicer"}
                pj["visualInteractions"] = [{"source": src["Filtre " + f.replace("'", "’")], "target": v["name"], "type": "NoFilter"} for f, v in p.libres]
            if p.cachee or p.genre:
                pj["visibility"] = "HiddenInViewMode"
            w(rp / "definition/pages" / p.nom / "page.json", pj)
            for v in p.visuels:
                w(rp / "definition/pages" / p.nom / "visuals" / v["name"] / "visual.json", v)
        w(rp / "definition/pages/pages.json", {"$schema": SCH + "pagesMetadata/1.1.0/schema.json", "pageOrder": [p.nom for p in s.pages], "activePageName": s.pages[0].nom})
        w(s.racine / f"{s.nom}.pbip", {"version": "1.0", "artifacts": [{"report": {"path": f"{s.nom}.Report"}}], "settings": {"enableAutoRecovery": True}})
        w(s.racine / ".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
        print(f"{s.nom} : {len(s.tables)} tables, {len(s.mes)} mesures, {len(s.rels)} relations, {len(s.pages)} pages, {sum(len(p.visuels) for p in s.pages)} visuels")
