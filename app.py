import asyncio
import os
import re
from html import escape
from copy import copy
import hmac
import base64
import requests
from zoneinfo import ZoneInfo
from urllib.parse import quote
import random
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from io import BytesIO
import pandas as pd
import streamlit as st
import edge_tts
from openpyxl import load_workbook
from filelock import FileLock

st.set_page_config(page_title='Mon dictionnaire', page_icon='📖', layout='wide')
FICHIER = Path(__file__).resolve().parent / 'dictionnaire_3.xlsx'
JOUEURS = ['Marlène', 'Marie-Line', 'Martin', 'Florence', 'Laura']
VOICES = {
    'Vivienne (femme)': ('fr-FR-VivienneMultilingualNeural', '+0%', '+0Hz'),
    'Rémy (homme)': ('fr-FR-RemyMultilingualNeural', '+0%', '+0Hz'),
    'Denise (adulte)': ('fr-FR-DeniseNeural', '-12%', '+0Hz'),
    'Rémy (lent)': ('fr-FR-RemyMultilingualNeural', '-12%', '+0Hz'),
    'Éloïse (enfant)': ('fr-FR-EloiseNeural', '-12%', '+0Hz'),
    'Henri (jeune)': ('fr-FR-HenriNeural', '-5%', '+25Hz'),
}

def formater_texte(texte):
    texte = str(texte or '')
    texte = re.sub(r'<br\s*/?>', '\n', texte, flags=re.IGNORECASE)
    return texte.replace('\r\n', '\n').replace('\r', '\n').replace('|', '\n')


def formater_definition(texte):
    texte = formater_texte(texte)
    # Séparer les sens numérotés sans toucher aux décimales (1.5).
    return re.sub(r'[ \t]+(?=\d{1,2}\.[ \t]+\S)', '\n', texte)


def afficher_texte(texte):
    st.markdown('<div style="white-space: pre-wrap; overflow-wrap: anywhere;">'
                + escape(formater_texte(texte)) + '</div>', unsafe_allow_html=True)


def afficher_rubrique(titre, texte, grand=False, espace=True):
    marge = '16px' if espace else '0'
    style = 'font-size: 26px; font-weight: 600;' if grand else 'font-weight: 700;'
    st.markdown(
        f'<div style="margin-top: {marge};">'
        f'<div style="{style}">{escape(titre)}</div>'
        '<div style="white-space: pre-wrap; overflow-wrap: anywhere;">'
        + escape(formater_texte(texte).strip()) + '</div></div>',
        unsafe_allow_html=True
    )


def afficher_traductions(idx, ligne, joueur):
    for titre, colonne in [('🇪🇸 Español', 'Mot_ES'), ('🇬🇧 English', 'Mot_EN')]:
        mot = str(ligne.get(colonne, '')).strip()
        afficher_rubrique(titre, mot or '—')


def normaliser(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s).casefold()) if not unicodedata.combining(c)).replace('œ','oe').replace('’', "'").strip()

def colonnes_joueur(joueur):
    return [f'{joueur} - {s}' for s in ('Je savais', 'J’ai appris', 'Date et heure')]

def configuration():
    try:
        token = st.secrets.get('GITHUB_TOKEN', '')
    except FileNotFoundError:
        token = ''
    if not token:
        if st.secrets is not None:
            try:
                if st.secrets.get('GITHUB_REPO'):
                    raise ValueError('GITHUB_TOKEN manquant dans les secrets.')
            except FileNotFoundError:
                pass
        if str(FICHIER).startswith('/mount/src/'):
            raise ValueError('Configurez GITHUB_TOKEN dans les secrets Streamlit Cloud.')
        return None
    repo = st.secrets.get('GITHUB_REPO', 'mdlvgn/dictionnaire')
    branche = st.secrets.get('GITHUB_BRANCH', 'main')
    fichier = st.secrets.get('GITHUB_FILE', 'dictionnaire_3.xlsx')
    url = f'https://api.github.com/repos/{repo}/contents/{quote(fichier, safe="/")}'
    return url, branche, {'Authorization': f'Bearer {token}', 'Accept': 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28'}


def lire_source(cfg=None):
    if cfg is None:
        cfg = configuration()
    if not cfg:
        return FICHIER.read_bytes(), None
    url, branche, headers = cfg
    rep = requests.get(url, headers=headers, params={'ref': branche}, timeout=90)
    rep.raise_for_status()
    meta = rep.json()
    if meta.get('encoding') == 'base64':
        contenu = base64.b64decode(meta['content'])
    else:
        # Le SHA identifie exactement la version téléchargée.
        blob = requests.get(meta['git_url'], headers={**headers, 'Accept': 'application/vnd.github.raw+json'}, timeout=120)
        blob.raise_for_status()
        contenu = blob.content
    return contenu, meta['sha']


class Conflit(Exception):
    pass


def sauvegarder(wb, sha, cfg):
    if not cfg:
        tmp = FICHIER.with_suffix('.tmp.xlsx')
        try:
            wb.save(tmp)
            tmp.replace(FICHIER)
        finally:
            tmp.unlink(missing_ok=True)
        return
    url, branche, headers = cfg
    buffer = BytesIO()
    wb.save(buffer)
    rep = requests.put(url, headers=headers, json={
        'message': 'Modifier le dictionnaire Excel',
        'content': base64.b64encode(buffer.getvalue()).decode('ascii'),
        'sha': sha, 'branch': branche}, timeout=180)
    if rep.status_code in (409, 422):
        _, actuel = lire_source(cfg)
        if actuel != sha:
            raise Conflit('Le fichier a été modifié simultanément.')
    rep.raise_for_status()


def charger(version):
    contenu, _ = lire_source()
    df = pd.read_excel(BytesIO(contenu), sheet_name='Dictionnaire', dtype=str).fillna('')
    df.columns = [str(c).replace("'", '’') for c in df.columns]
    df['_norm'] = df['Mot'].map(normaliser)
    return df[df['_norm'].ne('')]


def assurer_colonnes(ws):
    cols = {str(c.value).replace("'", '’'): c.column for c in ws[1]}
    modifie = False
    for joueur in JOUEURS:
        for titre in colonnes_joueur(joueur):
            if titre not in cols:
                ancien = titre.replace('Date et heure', 'Date')
                numero = cols[ancien] if titre.endswith('Date et heure') and ancien in cols else ws.max_column + 1
                ws.cell(1, numero, titre)
                cols[titre] = numero
                modifie = True
    if modifie:
        ws.auto_filter.ref = ws.dimensions
    return cols, modifie


def modifier_excel(action, cfg=None):
    if cfg is None:
        cfg = configuration() or False
    with FileLock(str(FICHIER)+'.lock', timeout=60):
        for tentative in range(5):
            contenu, sha = lire_source(cfg)
            wb = load_workbook(BytesIO(contenu))
            try:
                ws = wb['Dictionnaire']
                cols, modifie = assurer_colonnes(ws)
                changement = action(ws, cols)
                if modifie or changement:
                    sauvegarder(wb, sha, cfg)
                return
            except Conflit:
                if tentative == 4:
                    raise
            finally:
                wb.close()


def ajouter_colonnes():
    modifier_excel(lambda ws, cols: False)


@st.cache_resource
def file_sauvegardes():
    return ThreadPoolExecutor(max_workers=1)



def enregistrer_reponse(idx, mot, joueur, statut, date, cfg, traductions):
    def action(ws, cols):
        r = int(idx) + 2
        if str(ws.cell(r, cols['Mot']).value) != str(mot):
            raise ValueError('Le mot a changé. Rechargez la page.')
        a, b, d = colonnes_joueur(joueur)
        ws.cell(r, cols[a]).value = '✓' if statut == 'savais' else None
        ws.cell(r, cols[b]).value = '✓' if statut == 'appris' else None
        cellule = ws.cell(r, cols[d])
        cellule.value = date
        cellule.number_format = 'dd/mm/yyyy hh:mm:ss'
        for champ, langue, source, texte in traductions:
            actuel = ws.cell(r, cols[champ]).value if champ in cols else None
            if str(actuel if actuel is not None else '') != source:
                continue  # Le français a changé depuis la traduction.
            titre = f'{champ}_{langue.upper()}'
            if titre not in cols:
                cols[titre] = ws.max_column + 1
                ws.cell(1, cols[titre], titre)
            cible = ws.cell(r, cols[titre])
            if not cible.value:
                cible.value = texte
                cible.data_type = 's'
        ws.auto_filter.ref = ws.dimensions
        return True
    modifier_excel(action, cfg)


def repondre(idx, mot, joueur, statut):
    if any(args[0] == idx and args[2] == joueur and (not f.done() or f.exception() is not None) for args, f in st.session_state.get('sauvegardes', [])):
        st.session_state.erreur = 'Ce mot est déjà en cours de sauvegarde. Attendez ou réessayez la sauvegarde.'
        return
    date = datetime.now(ZoneInfo('Europe/Malta')).replace(tzinfo=None, microsecond=0)
    traductions = []
    args = (idx, mot, joueur, statut, date, configuration() or False, tuple(traductions))
    futur = file_sauvegardes().submit(enregistrer_reponse, *args)
    st.session_state.setdefault('sauvegardes', []).append((args, futur))
    df = st.session_state.df_jeu
    a, b, d = colonnes_joueur(joueur)
    df.at[idx, a] = '✓' if statut == 'savais' else ''
    df.at[idx, b] = '✓' if statut == 'appris' else ''
    df.at[idx, d] = date.strftime('%d/%m/%Y %H:%M:%S')
    for champ, langue, source, texte in traductions:
        titre = f'{champ}_{langue.upper()}'
        if titre not in df.columns:
            df[titre] = ''
        df.at[idx, titre] = texte
    # Conserver la recherche et tirer un autre résultat au hasard.
    navigation = st.session_state.get('navigation_recherche')
    if navigation:
        cle, indices = navigation
        if idx in indices:
            suivants = [i for i in indices if i != idx]
            non_etudies = [i for i in suivants if not any(str(df.at[i, c]).strip().lower() in {'✓','✔','x','oui','true','1','1.0'} for c in (a,b))]
            candidats = non_etudies or suivants
            st.session_state[cle] = random.choice(candidats) if candidats else idx
    st.session_state.courant = None
    st.session_state.pop('audio', None)
    st.session_state[f'historique_page_{joueur}'] = 0


@st.fragment(run_every=2)
def suivi_sauvegardes():
    reste = []
    erreurs = []
    for args, futur in st.session_state.get('sauvegardes', []):
        if not futur.done():
            reste.append((args, futur))
        elif futur.exception() is not None:
            erreurs.append((args, futur))
    st.session_state.sauvegardes = reste + erreurs
    if reste:
        st.caption(f'⏳ {len(reste)} réponse(s) en cours de sauvegarde…')
    if erreurs:
        st.error(f'{len(erreurs)} sauvegarde(s) en échec. Ne fermez pas la page.')
        if st.button('Réessayer les sauvegardes'):
            st.session_state.sauvegardes = reste + [
                (args, file_sauvegardes().submit(enregistrer_reponse, *args))
                for args, _ in erreurs
            ]
            st.rerun(scope='fragment')


async def generer_audio(texte, voice, rate, pitch):
    buffer = BytesIO()
    async for chunk in edge_tts.Communicate(texte,voice,rate=rate,pitch=pitch).stream():
        if chunk['type'] == 'audio':
            buffer.write(chunk['data'])
    return buffer.getvalue()

@st.cache_data(show_spinner=False, max_entries=64, ttl=3600)
def generer_audio_sync(texte, voice, rate, pitch):
    with ThreadPoolExecutor(max_workers=1) as pool:
        return pool.submit(lambda: asyncio.run(generer_audio(texte,voice,rate,pitch))).result()

try:
    if 'df_jeu' not in st.session_state:
        cfg = configuration()
        version = 'github' if cfg else FICHIER.stat().st_mtime_ns
        df = charger(version)
        if any(c not in df.columns for j in JOUEURS for c in colonnes_joueur(j)):
            ajouter_colonnes()
            df = charger('github' if cfg else FICHIER.stat().st_mtime_ns)
        st.session_state.df_jeu = df.copy()
    df = st.session_state.df_jeu
except Exception as e:
    st.error(f'Impossible de lire ou mettre à jour Excel : {e}'); st.stop()

CHAMPS_EDITEUR = ['Mot', 'Catégorie', 'Définition', 'Exemples', 'Synonymes', 'Antonymes', 'Mot_ES', 'Mot_EN']

def editeur_autorise():
    try:
        secret = str(st.secrets.get('EDITOR_PASSWORD', ''))
    except FileNotFoundError:
        secret = ''
    return bool(secret) and hmac.compare_digest(str(st.session_state.get('editeur_secret', '')).encode(), secret.encode())

with st.sidebar.expander('🔒 Mode éditeur'):
    if editeur_autorise():
        st.success('Mode éditeur actif')
        st.checkbox('➕ Ajouter un mot', key='ajouter_mot')
        if st.button('Se déconnecter'):
            st.session_state.pop('editeur_secret', None)
            st.session_state.pop('ajouter_mot', None)
            st.rerun()
    else:
        with st.form('connexion_editeur', clear_on_submit=True):
            mdp = st.text_input('Mot de passe', type='password')
            if st.form_submit_button('Se connecter'):
                try:
                    secret = str(st.secrets.get('EDITOR_PASSWORD', ''))
                except FileNotFoundError:
                    secret = ''
                if secret and hmac.compare_digest(mdp.encode(), secret.encode()):
                    st.session_state.editeur_secret = secret
                    st.rerun()
                else:
                    st.error('Mot de passe incorrect ou non configuré.')

def enregistrer_edition(idx, anciens, valeurs):
    if not editeur_autorise():
        raise PermissionError('Connexion éditeur requise.')
    if not valeurs['Mot'].strip() or not valeurs['Définition'].strip():
        raise ValueError('Le mot et la définition sont obligatoires.')
    def action(ws, cols):
        if idx is None:
            r = ws.max_row + 1
        else:
            r = int(idx) + 2
            for champ, ancien in anciens.items():
                actuel = ws.cell(r, cols[champ]).value if champ in cols else None
                if str(actuel if actuel is not None else '') != ancien:
                    raise ValueError('Cette entrée a changé. Rechargez la page avant de modifier.')
        for champ, valeur in valeurs.items():
            if idx is not None and valeur != anciens.get(champ, ''):
                for langue in ('ES', 'EN'):
                    titre = f'{champ}_{langue}'
                    if titre in cols and titre not in valeurs:
                        ws.cell(r, cols[titre]).value = None
            if champ not in cols:
                cols[champ] = ws.max_column + 1
                ws.cell(1, cols[champ], champ)
            cellule = ws.cell(r, cols[champ])
            cellule.value = valeur or None
            if valeur:
                cellule.data_type = 's'
            if champ not in ('Mot', 'Catégorie'):
                alignement = copy(cellule.alignment)
                alignement.wrap_text = True
                cellule.alignment = alignement
        ws.auto_filter.ref = ws.dimensions
        return True
    modifier_excel(action)


def formulaire_editeur(idx=None, ligne=None):
    if not editeur_autorise():
        return
    anciens = {c: str(ligne.get(c, '')) if ligne is not None else '' for c in CHAMPS_EDITEUR}
    cle = f"nouveau_{st.session_state.get('numero_ajout', 0)}" if idx is None else str(idx)
    with st.expander('➕ Ajouter un mot' if idx is None else '✏️ Modifier cette entrée', expanded=idx is None):
        with st.form('edition_' + cle):
            valeurs = {}
            for champ in CHAMPS_EDITEUR:
                if champ == 'Mot_ES':
                    st.markdown('**Traductions**')
                titre = {'Mot_ES': '🇪🇸 Español', 'Mot_EN': '🇬🇧 English'}.get(champ, champ)
                court = champ in ('Mot', 'Catégorie', 'Mot_ES', 'Mot_EN')
                widget = st.text_input if court else st.text_area
                valeurs[champ] = widget(titre, value=anciens[champ] if court else (formater_definition(anciens[champ]) if champ == 'Définition' else formater_texte(anciens[champ])), key=f'edit_{cle}_{champ}')
            soumis = st.form_submit_button('💾 Enregistrer dans Excel')
        if soumis:
            if st.session_state.get('sauvegardes'):
                st.warning('Attendez la fin des sauvegardes des réponses avant de modifier.')
                return
            try:
                valeurs['Définition'] = formater_definition(valeurs['Définition'])
                enregistrer_edition(idx, anciens, valeurs)
                st.session_state.pop('df_jeu', None)
                st.session_state.pop('audio', None)
                if idx is None:
                    st.session_state.numero_ajout = st.session_state.get('numero_ajout', 0) + 1
                st.session_state.message = 'Mot ajouté dans Excel.' if idx is None else 'Modification enregistrée dans Excel.'
                st.rerun()
            except Exception as e:
                st.error(f'Enregistrement impossible : {e}')

suivi_sauvegardes()
joueur = st.sidebar.radio('👤 Qui joue ?', JOUEURS)
a,b,d = colonnes_joueur(joueur)
def coche(v):
    return str(v).strip().lower() in {'✓','✔','x','oui','true','1','1.0'}
savais, appris = df[a].map(coche), df[b].map(coche)
vus = savais | appris
if st.session_state.get('joueur') != joueur:
    st.session_state.joueur = joueur
    st.session_state.recherche = ''
    st.session_state.recherche_avancee = ''
    st.session_state.courant = None
    st.session_state.pop('audio',None)
st.title(f'📖 Mon dictionnaire — {joueur}')
for col, label, valeur in zip(st.columns(5), ['Total','Mots étudiés','Je savais','J’ai appris','Restants'], [len(df),vus.sum(),savais.sum(),appris.sum(),len(df)-vus.sum()]):
    col.metric(label, f'{valeur:,}'.replace(',',' '))
progression = float(vus.mean()) if len(df) else 0.
pourcentage = progression * 100
affichage = f"{pourcentage:.2f}".replace(".", ",")
st.markdown(f"""
<div style="margin-bottom: 15px;">
  <div style="font-size: 14px; margin-bottom: 8px;">{affichage} % des mots étudiés</div>
  <div role="progressbar" aria-valuenow="{pourcentage}" aria-valuemin="0" aria-valuemax="100"
       style="background-color:#302e2b;border-radius:10px;height:10px;width:100%;overflow:hidden;">
    <div style="background-color:#22c55e;width: {pourcentage}%;min-width: 0px;height:100%;border-radius:10px;"></div>
  </div>
</div>
""", unsafe_allow_html=True)
if 'message' in st.session_state: st.success(st.session_state.pop('message'))
if 'erreur' in st.session_state: st.error(st.session_state.pop('erreur'))
def afficher_historique():
    with st.expander(f'📚 Mes derniers mots ({int(vus.sum())} mots étudiés)'):
        historique = df.loc[vus, ['Mot', 'Catégorie', 'Définition', d]].copy()
        historique['Statut'] = savais.loc[historique.index].map({True: '✅ Je savais', False: '💡 J’ai appris'})
        if historique.empty:
            st.info('Aucun mot étudié pour le moment.')
            return
        historique['_date'] = pd.to_datetime(historique[d], format='mixed', dayfirst=True, errors='coerce')
        historique = historique.sort_values('_date', ascending=False, kind='stable', na_position='last')
        taille = 20
        total = len(historique)
        pages = (total + taille - 1) // taille
        cle = f'historique_page_{joueur}'
        numero = max(0, min(st.session_state.get(cle, 0), pages - 1))
        st.session_state[cle] = numero
        extrait = historique.iloc[numero * taille:(numero + 1) * taille].copy()
        extrait['Date et heure'] = extrait['_date'].dt.strftime('%d/%m/%Y %H:%M:%S').fillna('')
        tableau = extrait[['Mot', 'Catégorie', 'Définition', 'Statut', 'Date et heure']].fillna('')
        tableau['Définition'] = tableau['Définition'].map(formater_definition)
        html = tableau.to_html(index=False, escape=True, classes='historique-mots', border=0)
        st.markdown("""
<style>
.historique-mots { width: 100%; table-layout: fixed; border-collapse: collapse; }
.historique-mots th, .historique-mots td {
    white-space: pre-wrap !important;
    overflow-wrap: anywhere;
    vertical-align: top;
    text-align: left;
    padding: 8px;
}
.historique-mots th:nth-child(1) { width: 15%; }
.historique-mots th:nth-child(2) { width: 12%; }
.historique-mots th:nth-child(3) { width: 43%; }
.historique-mots th:nth-child(4) { width: 15%; }
.historique-mots th:nth-child(5) { width: 15%; }
</style>
""" + html, unsafe_allow_html=True)
        precedent, info, suivant = st.columns([1, 2, 1])
        def changer_page(delta):
            st.session_state[cle] = numero + delta
        precedent.button('← Page précédente', key=f'hist_prec_{joueur}', disabled=numero == 0, on_click=changer_page, args=(-1,), use_container_width=True)
        info.caption(f'Page {numero + 1} / {pages} — {total} mots étudiés')
        suivant.button('Page suivante →', key=f'hist_suiv_{joueur}', disabled=numero >= pages - 1, on_click=changer_page, args=(1,), use_container_width=True)

if editeur_autorise() and st.session_state.get('ajouter_mot'):
    formulaire_editeur()
def activer_recherche(cle_autre):
    st.session_state[cle_autre] = ''

col_mot, col_avancee = st.columns([1, 1.3])
with col_mot:
    q = normaliser(st.text_input('🔍 Rechercher un mot', key='recherche',
        placeholder='Ex. pèlerinage', on_change=activer_recherche,
        args=('recherche_avancee',)))
with col_avancee:
    qa = normaliser(st.text_input('🔎 Recherche avancée dans le dictionnaire',
        key='recherche_avancee', placeholder='Ex. anc. fr, Suisse, Belgique, Canada',
        on_change=activer_recherche, args=('recherche',)))
st.session_state.navigation_recherche = None
if qa:
    champs = ['Mot', 'Définition', 'Exemples', 'Synonymes']
    masque = pd.Series(False, index=df.index)
    for champ in champs:
        if champ in df.columns:
            masque |= df[champ].map(normaliser).str.contains(qa, regex=False)
    resultats = df.loc[masque].sort_values('_norm', kind='stable')
    st.caption(f'{len(resultats)} résultat(s)')
    if resultats.empty:
        st.warning('Aucun résultat trouvé.'); afficher_historique(); st.stop()
    idx = st.selectbox('Résultats de la recherche avancée', resultats.index.tolist(),
        format_func=lambda i: f"{df.at[i,'Mot']} — {df.loc[i].get('Catégorie','')}",
        key=f'resultat_avance_{qa}')
    st.session_state.navigation_recherche = (f'resultat_avance_{qa}', resultats.index.tolist())
elif q:
    exact = df['_norm'].eq(q)
    debut = df['_norm'].str.startswith(q)
    contient = df['_norm'].str.contains(q,regex=False)
    resultats = pd.concat([df[exact],df[debut & ~exact],df[contient & ~debut]])
    if resultats.empty:
        st.warning('Mot introuvable.'); afficher_historique(); st.stop()
    idx = st.selectbox('Résultats',resultats.index.tolist(),format_func=lambda i: f"{df.at[i,'Mot']} — {df.loc[i].get('Catégorie','')}",key=f'resultat_{q}')
    st.session_state.navigation_recherche = (f'resultat_{q}', resultats.index.tolist())
else:
    restants = df.index[~vus].tolist()
    if not restants:
        st.success('Tous les mots ont été étudiés !'); afficher_historique(); st.stop()
    if st.session_state.get('courant') not in restants:
        st.session_state.courant = random.choice(restants)
    idx = st.session_state.courant
ligne = df.loc[idx]
voice_label = st.sidebar.selectbox('Voix', list(VOICES), key='voice_select')
# Colonnes compactes pour rapprocher le bouton du titre.
st.markdown("""<style>
.st-key-entete_mot [data-testid="stHorizontalBlock"] {align-items:center; gap: 18px;}
.st-key-entete_mot [data-testid="stColumn"] {flex: 0 1 auto !important; width: auto !important; min-width: 0 !important;}
.st-key-entete_mot [data-testid="stColumn"]:last-child {flex-shrink: 0 !important;}
</style>""", unsafe_allow_html=True)
with st.container(key='entete_mot'):
    titre, son = st.columns([3, 1])
    with titre:
        st.header(ligne['Mot'])
    with son:
        lire = st.button('🔊 Écouter', key=f'lire_{idx}')
st.caption(ligne.get('Catégorie',''))
definition = formater_definition(ligne.get('Définition', ''))
afficher_rubrique('Définition', definition or 'Définition non disponible.', grand=True, espace=False)
parties = [str(ligne['Mot']), 'Définition. ' + definition]
for champ in ['Exemples', 'Synonymes', 'Antonymes']:
    if ligne.get(champ):
        texte = formater_texte(ligne[champ])
        afficher_rubrique(f'{champ} :', texte)
        parties.append(champ + '. ' + texte)
texte_audio = '. '.join(parties)
identite = (joueur,int(idx),voice_label,texte_audio)
ancien = st.session_state.get('audio')
change_voix = bool(ancien and ancien[0][:2] == identite[:2] and ancien[0][2] != voice_label)
if ancien and ancien[0] != identite:
    st.session_state.pop('audio',None)
if lire or change_voix:
    try:
        with st.spinner('Génération de la voix…'):
            audio = generer_audio_sync(texte_audio,*VOICES[voice_label])
            if not audio: raise ValueError('Audio vide')
        st.session_state.audio = (identite,audio)
    except Exception as e:
        st.error(f'Lecture vocale indisponible : {e}')
@st.cache_data(ttl=86400, show_spinner=False)
def lien_wikipedia(mot):
    try:
        reponse = requests.get(
            "https://fr.wikipedia.org/w/api.php",
            params={
                "action": "query",
                "titles": mot,
                "redirects": 1,
                "prop": "info",
                "inprop": "url",
                "format": "json"
            },
            headers={
                "User-Agent": "MonDictionnaire/1.0"
            },
            timeout=3
        )
        reponse.raise_for_status()
        pages = reponse.json()["query"]["pages"]

        for page in pages.values():
            if "missing" not in page:
                return page.get("fullurl")

    except Exception:
        pass

    return None

url_wiki = lien_wikipedia(str(ligne["Mot"]))

if url_wiki:
    st.markdown(f"[🌐 Voir sur Wikipédia]({url_wiki})")
if st.session_state.get('audio'):
    st.audio(st.session_state.audio[1],format='audio/mp3',autoplay=bool(lire or change_voix))
    if st.button('⏹ Arrêter la lecture'):
        st.session_state.pop('audio',None)
        st.rerun()
if vus.loc[idx]:
    st.info('Déjà noté : '+('Je savais' if savais.loc[idx] else 'J’ai appris')+' — '+str(ligne[d]))
formulaire_editeur(idx, ligne)
afficher_traductions(idx, ligne, joueur)
c1,c2 = st.columns(2)
c1.button('✅ Je savais',on_click=repondre,args=(idx,ligne['Mot'],joueur,'savais'),use_container_width=True)
c2.button('💡 J’ai appris',on_click=repondre,args=(idx,ligne['Mot'],joueur,'appris'),type='primary',use_container_width=True)

# Historique des mots étudiés
afficher_historique()
