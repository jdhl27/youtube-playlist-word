# app.py
from flask import Flask, render_template, request, send_file, jsonify
from flask_cors import CORS
import requests
import io
import re
import os

app = Flask(__name__)
CORS(app, expose_headers=["Content-Disposition"])

# ========================================
#  API KEY DE YOUTUBE
# ========================================
YOUTUBE_API_KEY = os.environ.get("YOUTUBE_API_KEY", "")
# ========================================


def extract_playlist_id(url):
    """Extrae el ID de la playlist de la URL"""
    patterns = [
        r'list=([a-zA-Z0-9_-]+)',
        r'playlist\?list=([a-zA-Z0-9_-]+)'
    ]
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    return None


def get_playlist_info(playlist_id):
    """Obtiene información de la playlist usando YouTube Data API v3"""

    # Primero obtener información básica de la playlist
    playlist_url = "https://www.googleapis.com/youtube/v3/playlists"
    playlist_params = {
        'part': 'snippet',
        'id': playlist_id,
        'key': YOUTUBE_API_KEY
    }

    try:
        playlist_response = requests.get(playlist_url, params=playlist_params)
        playlist_response.raise_for_status()
        playlist_data = playlist_response.json()

        if 'items' not in playlist_data or len(playlist_data['items']) == 0:
            raise Exception(
                "Playlist no encontrada. Verifica que la URL sea correcta y que la playlist sea pública.")

        playlist_title = playlist_data['items'][0]['snippet']['title']

        # Ahora obtener todos los videos de la playlist
        videos = []
        next_page_token = None

        while True:
            items_url = "https://www.googleapis.com/youtube/v3/playlistItems"
            items_params = {
                'part': 'snippet',
                'playlistId': playlist_id,
                'maxResults': 50,
                'key': YOUTUBE_API_KEY
            }

            if next_page_token:
                items_params['pageToken'] = next_page_token

            items_response = requests.get(items_url, params=items_params)
            items_response.raise_for_status()
            items_data = items_response.json()

            for item in items_data.get('items', []):
                snippet = item['snippet']
                title = snippet.get('title', 'Sin título')
                channel = snippet.get('videoOwnerChannelTitle', snippet.get(
                    'channelTitle', 'Desconocido'))

                # Limpiar el nombre del canal (quitar texto después de " - Topic" si existe)
                if ' - Topic' in channel:
                    channel = channel.split(' - Topic')[0]

                videos.append({
                    'title': title,
                    'artist': channel
                })

            next_page_token = items_data.get('nextPageToken')
            if not next_page_token:
                break

        return {
            'title': playlist_title,
            'songs': videos
        }

    except requests.exceptions.HTTPError as e:
        if e.response.status_code == 403:
            raise Exception(
                "API Key inválida o límite de cuota excedido. Verifica tu API Key.")
        elif e.response.status_code == 404:
            raise Exception(
                "Playlist no encontrada. Verifica que la URL sea correcta.")
        else:
            raise Exception(f"Error HTTP {e.response.status_code}: {str(e)}")
    except Exception as e:
        raise Exception(f"Error al obtener información de YouTube: {str(e)}")


from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import io

def create_word(playlist_data):
    """Genera un archivo Word editable con formato simple y fuente Aptos"""

    buffer = io.BytesIO()
    doc = Document()

    # ----- TÍTULO -----
    title = doc.add_heading(playlist_data['title'], level=1)
    run = title.runs[0]
    run.font.size = Pt(26)
    run.bold = True
    run.font.name = "Aptos"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), "Aptos")

    doc.add_paragraph("")  # Espacio

    # ----- LISTA -----
    for idx, song in enumerate(playlist_data['songs'], 1):
        p = doc.add_paragraph()

        # Número
        run_num = p.add_run(f"{idx}. ")
        run_num.font.size = Pt(14)
        run_num.font.name = "Aptos"
        run_num._element.rPr.rFonts.set(qn('w:eastAsia'), "Aptos")

        # Título en negrita
        run_title = p.add_run(f"{song['title']}")
        run_title.font.bold = True
        run_title.font.size = Pt(14)
        run_title.font.name = "Aptos"
        run_title._element.rPr.rFonts.set(qn('w:eastAsia'), "Aptos")

        # Separador
        run_sep = p.add_run(" – ")
        run_sep.font.size = Pt(14)
        run_sep.font.name = "Aptos"
        run_sep._element.rPr.rFonts.set(qn('w:eastAsia'), "Aptos")

        # Artista
        run_artist = p.add_run(song['artist'])
        run_artist.font.size = Pt(14)
        run_artist.font.name = "Aptos"
        run_artist._element.rPr.rFonts.set(qn('w:eastAsia'), "Aptos")

    # ----- FOOTER -----
    from datetime import datetime
    doc.add_paragraph("")
    footer = doc.add_paragraph(
        f"Total de canciones: {len(playlist_data['songs'])} | "
        f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    )
    run_footer = footer.runs[0]
    run_footer.font.size = Pt(9)
    run_footer.font.name = "Aptos"
    run_footer._element.rPr.rFonts.set(qn('w:eastAsia'), "Aptos")

    # Guardar documento
    doc.save(buffer)
    buffer.seek(0)
    return buffer




@app.route('/')
def index():
    return render_template('index.html')


@app.route('/check-api', methods=['GET'])
def check_api():
    """Endpoint para verificar si la API Key está configurada"""
    if not YOUTUBE_API_KEY:
        return jsonify({
            'configured': False,
            'message': 'API Key no configurada. Por favor configura tu YouTube API Key en app.py'
        }), 400
    return jsonify({'configured': True})


@app.route('/generate', methods=['POST'])
def generate():
    try:
        # Verificar API Key
        if not YOUTUBE_API_KEY:
            return jsonify({
                'error': 'API Key no configurada. Por favor lee las instrucciones en app.py'
            }), 500

        data = request.get_json()
        url = data.get('url')

        if not url:
            return jsonify({'error': 'URL no proporcionada'}), 400

        # Validar URL de YouTube
        if 'youtube.com' not in url and 'youtu.be' not in url:
            return jsonify({'error': 'Por favor proporciona una URL válida de YouTube'}), 400

        # Extraer playlist ID
        playlist_id = extract_playlist_id(url)
        if not playlist_id:
            return jsonify({'error': 'No se pudo extraer el ID de la playlist. Verifica la URL.'}), 400

        # Obtener información de la playlist
        playlist_data = get_playlist_info(playlist_id)

        if not playlist_data['songs']:
            return jsonify({'error': 'No se encontraron canciones en la playlist'}), 400

        # Generar Word
        word_buffer = create_word(playlist_data)

        # Nombre del archivo
        filename = f"{playlist_data['title'].replace(' ', '_').replace('/', '-')[:50]}.docx"

        return send_file(
            word_buffer,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=filename
        )

    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True, port=3000, host='0.0.0.0')

"""
========================================
CÓMO OBTENER TU YOUTUBE API KEY
========================================

PASO 1: Ve a Google Cloud Console
https://console.cloud.google.com/

PASO 2: Crea un nuevo proyecto
- Haz clic en "Select a project" (arriba)
- Haz clic en "NEW PROJECT"
- Nombre: "YouTube Playlist PDF"
- Haz clic en "CREATE"

PASO 3: Habilita la YouTube Data API v3
- Ve a: https://console.cloud.google.com/apis/library
- Busca "YouTube Data API v3"
- Haz clic en "YouTube Data API v3"
- Haz clic en "ENABLE"

PASO 4: Crea credenciales (API Key)
- Ve a: https://console.cloud.google.com/apis/credentials
- Haz clic en "CREATE CREDENTIALS"
- Selecciona "API key"
- COPIA la API Key que aparece
- (Opcional) Haz clic en "RESTRICT KEY" para mayor seguridad
  - En "API restrictions" selecciona "Restrict key"
  - Marca solo "YouTube Data API v3"
  - Guarda

PASO 5: Pega tu API Key
- Abre app.py
- Busca la línea: YOUTUBE_API_KEY = "TU_API_KEY_AQUI"
- Reemplaza "TU_API_KEY_AQUI" con tu API Key real
- Ejemplo: YOUTUBE_API_KEY = "AIzaSyDxxxxxxxxxxxxxxxxxxxxxxxxxxxxx"

PASO 6: Reinicia la aplicación
- Detén el servidor (Ctrl+C)
- Ejecuta: python app.py

¡LISTO! Ya puedes usar la aplicación.

LÍMITES GRATUITOS:
- 10,000 unidades de cuota por día (gratis)
- Cada consulta de playlist usa ~3 unidades
- Puedes procesar ~3,000 playlists por día

NOTA: La API Key es GRATUITA y no requiere tarjeta de crédito.
"""
