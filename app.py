import asyncio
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
FICHIER = Path(__file__).resolve().parent / 'dictionnaire.xlsx'
JOUEURS = ['Marlène', 'Marie-Line', 'Martin', 'Florence','Laura']
VOICES = {
    'Vivienne (femme)': ('fr-FR-VivienneMultilingualNeural', '+0%', '+0Hz'),
    'Rémy (homme)': ('fr-FR-RemyMultilingualNeural', '+0%', '+0Hz'),
    'Denise (adulte)': ('fr-FR-DeniseNeural', '-12%', '+0Hz'),
    'Rémy (lent)': ('fr-FR-RemyMultilingualNeural', '-12%', '+0Hz'),
    'Éloïse (enfant)': ('fr-FR-EloiseNeural', '-12%', '+0Hz'),
    'Henri (jeune)': ('fr-FR-HenriNeural', '-5%', '+25Hz'),
}

def normaliser(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s).casefold()) if not unicodedata.combining(c)).replace('œ','oe').replace('’', "'").strip()

def colonnes_joueur(joueur):
    return [f'{joueur} - {s}' for s in ('Je savais', 'J’ai appris', 'Date et heure')]

def sauvegarder(wb):
    tmp = FICHIER.with_suffix('.tmp.xlsx')
    try:
        wb.save(tmp)
        tmp.replace(FICHIER)
    finally:
        tmp.unlink(missing_ok=True)

@st.cache_data(show_spinner=False)
def charger(version):
    df = pd.read_excel(FICHIER, sheet_name='Dictionnaire', dtype=str).fillna('')
    df.columns = [str(c).replace("'", '’') for c in df.columns]
    df['_norm'] = df['Mot'].map(normaliser)
    return df[df['_norm'].ne('')]

def ajouter_colonnes():
    with FileLock(str(FICHIER)+'.lock', timeout=30):
        wb = load_workbook(FICHIER)
        try:
            ws = wb['Dictionnaire']
            cols = {str(c.value).replace("'", '’'):c.column for c in ws[1]}
            modifie = False
            for joueur in JOUEURS:
                for titre in colonnes_joueur(joueur):
                    if titre not in cols:
                        if titre.endswith('Date et heure') and titre.replace('Date et heure','Date') in cols:
                            ws.cell(1,cols[titre.replace('Date et heure','Date')]).value = titre
                        else:
                            ws.cell(1,ws.max_column+1,titre)
                        modifie = True
            if modifie:
                ws.auto_filter.ref = ws.dimensions
                sauvegarder(wb)
        finally:
            wb.close()

def repondre(idx, mot, joueur, statut):
    try:
        with FileLock(str(FICHIER)+'.lock', timeout=30):
            wb = load_workbook(FICHIER)
            try:
                ws = wb['Dictionnaire']
                cols = {str(c.value).replace("'", '’'):c.column for c in ws[1]}
                r = int(idx)+2
                if str(ws.cell(r,cols['Mot']).value) != str(mot):
                    raise ValueError('Le dictionnaire a changé. Rechargez la page.')
                a,b,d = colonnes_joueur(joueur)
                ws.cell(r,cols[a]).value = '✓' if statut == 'savais' else None
                ws.cell(r,cols[b]).value = '✓' if statut == 'appris' else None
                cellule = ws.cell(r,cols[d])
                cellule.value = datetime.now().replace(microsecond=0)
                cellule.number_format = 'dd/mm/yyyy hh:mm:ss'
                sauvegarder(wb)
            finally:
                wb.close()
        st.session_state.recherche = ''
        st.session_state.courant = None
        st.session_state.pop('audio',None)
        st.session_state.message = f'Réponse enregistrée : {mot}'
    except Exception as e:
        st.session_state.erreur = f'Enregistrement impossible. Fermez Excel puis réessayez. ({e})'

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

if not FICHIER.exists():
    st.error('Placez dictionnaire.xlsx à côté de app.py.'); st.stop()
try:
    df = charger(FICHIER.stat().st_mtime_ns)
    if any(c not in df.columns for j in JOUEURS for c in colonnes_joueur(j)):
        ajouter_colonnes()
        df = charger(FICHIER.stat().st_mtime_ns)
except Exception as e:
    st.error(f'Impossible de lire ou mettre à jour Excel : {e}'); st.stop()

joueur = st.sidebar.radio('👤 Qui joue ?', JOUEURS)
a,b,d = colonnes_joueur(joueur)
def coche(v):
    return str(v).strip().lower() in {'✓','✔','x','oui','true','1','1.0'}
savais, appris = df[a].map(coche), df[b].map(coche)
vus = savais | appris
if st.session_state.get('joueur') != joueur:
    st.session_state.joueur = joueur
    st.session_state.recherche = ''
    st.session_state.courant = None
    st.session_state.pop('audio',None)
st.title(f'📖 Mon dictionnaire — {joueur}')
for col, label, valeur in zip(st.columns(5), ['Total','Mots étudiés','Je savais','J’ai appris','Restants'], [len(df),vus.sum(),savais.sum(),appris.sum(),len(df)-vus.sum()]):
    col.metric(label, f'{valeur:,}'.replace(',',' '))
st.progress(float(vus.mean()) if len(df) else 0., text=f'{vus.sum()} / {len(df)} entrées étudiées')
if 'message' in st.session_state: st.success(st.session_state.pop('message'))
if 'erreur' in st.session_state: st.error(st.session_state.pop('erreur'))
q = normaliser(st.text_input('🔍 Rechercher un mot',key='recherche',placeholder='Ex. pèlerinage'))
if q:
    exact = df['_norm'].eq(q)
    debut = df['_norm'].str.startswith(q)
    contient = df['_norm'].str.contains(q,regex=False)
    resultats = pd.concat([df[exact],df[debut & ~exact],df[contient & ~debut]]).head(100)
    if resultats.empty:
        st.warning('Mot introuvable.'); st.stop()
    idx = st.selectbox('Résultats',resultats.index.tolist(),format_func=lambda i: f"{df.at[i,'Mot']} — {df.loc[i].get('Catégorie','')}",key=f'resultat_{q}')
else:
    restants = df.index[~vus].tolist()
    if not restants:
        st.success('Tous les mots ont été étudiés !'); st.stop()
    if st.session_state.get('courant') not in restants:
        st.session_state.courant = random.choice(restants)
    idx = st.session_state.courant
ligne = df.loc[idx]
titre, voix, son = st.columns([3,3,1])
with titre:
    st.header(ligne['Mot'])
    st.caption(ligne.get('Catégorie',''))
with voix:
    voice_label = st.selectbox('Voix',list(VOICES),key='voice_select')
with son:
    st.write('')
    lire = st.button('🔊 Écouter',key=f'lire_{idx}')
st.subheader('Définition')
st.write(ligne.get('Définition','') or 'Définition non disponible.')
parties = [str(ligne['Mot']), 'Définition. '+str(ligne.get('Définition',''))]
for champ in ['Exemples','Synonymes','Antonymes','Confondus']:
    if ligne.get(champ):
        st.markdown(f'**{champ} :**')
        for element in str(ligne[champ]).split('|'):
            if element.strip(): st.write(element.strip())
        parties.append(champ+'. '+str(ligne[champ]).replace('|','. '))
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
if st.session_state.get('audio'):
    st.audio(st.session_state.audio[1],format='audio/mp3',autoplay=bool(lire or change_voix))
    if st.button('⏹ Arrêter la lecture'):
        st.session_state.pop('audio',None)
        st.rerun()
if vus.loc[idx]:
    st.info('Déjà noté : '+('Je savais' if savais.loc[idx] else 'J’ai appris')+' — '+str(ligne[d]))
c1,c2 = st.columns(2)
c1.button('✅ Je savais',on_click=repondre,args=(idx,ligne['Mot'],joueur,'savais'),use_container_width=True)
c2.button('💡 J’ai appris',on_click=repondre,args=(idx,ligne['Mot'],joueur,'appris'),type='primary',use_container_width=True)
