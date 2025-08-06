import time
import uuid
import requests
import json
from flask import Flask, request, render_template, Response, redirect, url_for, send_file
from opencc import OpenCC
import io
import os
import threading
import logging

# 配置日誌
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

try:
    from docx import Document
    from pptx import Presentation
    from pptx.util import Inches
    LIBRARIES_AVAILABLE = True
except ImportError:
    LIBRARIES_AVAILABLE = False
    logging.warning("WARNING: python-docx and python-pptx libraries not found. Export features will not work.")
    Document = None
    Presentation = None

app = Flask(__name__)

# ————— 設定區 —————
CHROMA_URL = "http://xx.xxx.xxx.xx:8000/api/v1"
VLLM_MODELS = {
    "Qwen": {
        "url": "http://xxx.xxx.xxx.xxx:18300/v1",
        "api_name": "InferenceModel3"
    }
}
EMB_URL    = "http://xxx.xxx.xxx.xxx:23451/v1/embeddings"
EMB_MODEL = "multilingual-e5-large"
GEMINI_API_URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-preview-05-20:generateContent"
API_KEY = os.environ.get("GEMINI_API_KEY", "")

CHATROOMS_FILE = "chatrooms.json"

file_lock = threading.Lock()

def load_chatrooms():
    """從檔案載入聊天室資料，如果檔案不存在則返回空字典。
    同時會檢查資料結構的完整性。
    """
    with file_lock:
        if os.path.exists(CHATROOMS_FILE):
            try:
                with open(CHATROOMS_FILE, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    # 驗證頂層資料是否為字典
                    if not isinstance(data, dict):
                        logging.warning(f"Chatrooms file content is not a dictionary. Resetting. Content: {data}")
                        return {}
                    
                    # 驗證每個房間的結構
                    for room_id, room_data in list(data.items()):
                        if not isinstance(room_data, dict):
                            logging.warning(f"Room '{room_id}' data is not a dictionary. Resetting room. Data: {room_data}")
                            data[room_id] = {'name': f'房間: {room_id}', 'history': []}
                        else:
                            if 'name' not in room_data or not isinstance(room_data['name'], str):
                                logging.warning(f"Room '{room_id}' missing or invalid 'name'. Setting default. Name: {room_data.get('name')}")
                                room_data['name'] = f'房間: {room_id}'
                            if 'history' not in room_data or not isinstance(room_data['history'], list):
                                logging.warning(f"Room '{room_id}' missing or invalid 'history'. Resetting history. History: {room_data.get('history')}")
                                room_data['history'] = []
                            for i, msg in enumerate(room_data['history']):
                                if not isinstance(msg, dict) or 'role' not in msg or 'content' not in msg:
                                    logging.warning(f"Room '{room_id}' history message at index {i} is invalid. Removing. Message: {msg}")
                                    room_data['history'].pop(i)
                    return data
            except (json.JSONDecodeError, FileNotFoundError) as e:
                logging.warning(f"Failed to load chatrooms from {CHATROOMS_FILE}. Starting with empty chatrooms. Error: {e}")
                return {}
        return {}

def save_chatrooms(chatrooms_data):
    """將聊天室資料儲存到檔案中。"""
    with file_lock:
        with open(CHATROOMS_FILE, 'w', encoding='utf-8') as f:
            json.dump(chatrooms_data, f, ensure_ascii=False, indent=4)

@app.route("/")
def home():
    chatrooms = load_chatrooms()
    rooms_data = {rid: chatrooms[rid]['name'] for rid in chatrooms}
    return render_template("index.html",
                           rooms=rooms_data,
                           current=None,
                           VLLM_MODELS=VLLM_MODELS,
                           chat_history=json.dumps([]))

@app.route("/rooms", methods=["POST"])
def new_room():
    chatrooms = load_chatrooms()
    rid = uuid.uuid4().hex[:8]
    chatrooms[rid] = {'name': f'房間: {rid}', 'history': []}
    save_chatrooms(chatrooms)
    return redirect(url_for('room', room_id=rid))

@app.route("/room/<room_id>/delete", methods=["POST"])
def delete_room(room_id):
    chatrooms = load_chatrooms()
    chatrooms.pop(room_id, None)
    save_chatrooms(chatrooms)
    return redirect(url_for('home'))

@app.route("/room/<room_id>/clear", methods=["POST"])
def clear_room(room_id):
    chatrooms = load_chatrooms()
    if room_id in chatrooms:
        chatrooms[room_id]['history'] = []
    save_chatrooms(chatrooms)
    return redirect(url_for('room', room_id=room_id))

@app.route("/room/<room_id>")
def room(room_id):
    chatrooms = load_chatrooms()
    if room_id not in chatrooms:
        return redirect(url_for('home'))
    room_data = chatrooms[room_id]
    rooms_data = {rid: chatrooms[rid]['name'] for rid in chatrooms}
    
    # 增加日誌記錄，檢查 chat_history 是否為空
    logging.info(f"Loading room {room_id}, chat_history has {len(room_data['history'])} messages.")
    
    return render_template("index.html",
                           rooms=rooms_data,
                           current=room_id,
                           VLLM_MODELS=VLLM_MODELS,
                           chat_history=json.dumps(room_data['history']))

@app.route("/room/<room_id>/rename", methods=["POST"])
def rename_room(room_id):
    chatrooms = load_chatrooms()
    new_name = request.json.get('name')
    if room_id in chatrooms and new_name:
        chatrooms[room_id]['name'] = new_name
        save_chatrooms(chatrooms)
        return '', 204
    return '', 400

@app.route("/api/stream/<room_id>", methods=['POST'])
def api_stream(room_id):
    data = request.json
    query = data.get('query', '').strip()
    top_n = data.get('top_n', 5)
    target_lang = data.get('target_lang', 'zh-tw')
    model_k = data.get('model', 'Qwen')

    def generate(query, top_n, target_lang, model_k, room_id):
        model_info = VLLM_MODELS.get(model_k)
        vllm_url = model_info['url'] if model_info else list(VLLM_MODELS.values())[0]['url']
        vllm_api_name = model_info['api_name'] if model_info else list(VLLM_MODELS.values())[0]['api_name']

        cc = OpenCC('s2t')
        t0 = time.time()

        def send_status(message, status_type="status"):
            yield f"data: {json.dumps({'type': status_type, 'content': message})}\n\n"

        try:
            chatrooms = load_chatrooms()
            chat_history = chatrooms.get(room_id, {}).get('history', [])

            if not isinstance(chat_history, list):
                yield from send_status(f'⚠️ 錯誤: 對話歷史紀錄格式不正確，預期為列表，實際為 {type(chat_history)}')
                return

            MAX_TOKENS = 2000
            current_tokens = sum(len(msg.get('content', '')) for msg in chat_history if isinstance(msg, dict)) + len(query)
            while current_tokens > MAX_TOKENS and len(chat_history) > 2:
                chat_history.pop(0)
                chat_history.pop(0)
                current_tokens = sum(len(msg.get('content', '')) for msg in chat_history if isinstance(msg, dict)) + len(query)

            yield from send_status(f'⏳ Rewrite 開始 ({time.time()-t0:.2f}s)')
            rewrite_payload = {}
            try:
                rewrite_messages = [{"role": "system", "content": "你是搜尋優化器，將使用者查詢重寫成更適合向量檢索的形式，只回傳重寫後的查詢，勿多餘格式。 "}]
                
                for msg in chat_history[-2:]:
                    if not isinstance(msg, dict) or 'role' not in msg or 'content' not in msg:
                        yield from send_status(f'⚠️ 錯誤: 對話歷史紀錄中的訊息格式不正確，預期為字典且包含 role 和 content 鍵。訊息: {msg}')
                        return
                    rewrite_messages.append({"role": msg['role'], "content": msg['content']})
                rewrite_messages.append({"role": "user", "content": query})
                
                rewrite_payload = {"model": vllm_api_name, "messages": rewrite_messages}
                rr = requests.post(f"{vllm_url}/chat/completions", json=rewrite_payload)
                rr.raise_for_status()
                rewritten = rr.json()["choices"][0]["message"]["content"].strip()
                yield from send_status(f'⏳ Rewrite 完成 ({time.time()-t0:.2f}s)')
            except requests.exceptions.RequestException as e:
                yield from send_status(f'⚠️ Rewrite 失敗: {e}')
                return

            yield from send_status(f'⏳ 分類領域開始 ({time.time()-t0:.2f}s)')
            try:
                cr_payload = {"model": vllm_api_name, "messages": [{"role":"system","content":"你是分類器，將使用者查詢分類到以下其中一個領域：finance, hr, technical, marketing, general，僅回傳其中一個領域名稱。"}, {"role": "user", "content": rewritten}]}
                cr = requests.post(f"{vllm_url}/chat/completions", json=cr_payload)
                cr.raise_for_status()
                domain = cr.json()["choices"][0]["message"]["content"].strip().lower()
                yield from send_status(f'⏳ 分類領域：{domain} ({time.time()-t0:.2f}s)')
            except requests.exceptions.RequestException as e:
                yield from send_status(f'⚠️ 分類失敗: {e}')
                return
            
            yield from send_status(f'⏳ Embedding 開始 ({time.time()-t0:.2f}s)')
            try:
                emb_payload = {"model": EMB_MODEL, "input": rewritten}
                emb = requests.post(EMB_URL, json=emb_payload)
                emb.raise_for_status()
                vector = emb.json()["data"][0]["embedding"]
                yield from send_status(f'⏳ Embedding 完成 ({time.time()-t0:.2f}s)')
            except requests.exceptions.RequestException as e:
                yield from send_status(f'⚠️ Embedding 失敗: {e}')
                return

            yield from send_status(f'⏳ 搜尋開始 ({time.time()-t0:.2f}s)')
            hits = []
            try:
                cols_response = requests.get(f"{CHROMA_URL}/collections")
                cols_response.raise_for_status()
                cols = cols_response.json()
                
                if not isinstance(cols, list):
                    yield from send_status(f'⚠️ 搜尋失敗: collections API 返回的格式不正確，預期為列表。內容: {cols}')
                    return

                selected = [c for c in cols if domain in c.get("name", "").lower()] or cols
                for c in selected:
                    if not isinstance(c, dict) or 'id' not in c:
                        logging.warning(f"Skipping invalid collection entry: {c}")
                        continue

                    q_payload = {"query_embeddings":[vector],"n_results":top_n}
                    q_response = requests.post(f"{CHROMA_URL}/collections/{c['id']}/query", json=q_payload)
                    q_response.raise_for_status()
                    q_result = q_response.json()
                    
                    documents_list = q_result.get("documents", [])
                    distances_list = q_result.get("distances", [])
                    
                    if not (documents_list and isinstance(documents_list, list) and documents_list[0] and isinstance(documents_list[0], list)):
                        continue
                    
                    if not (distances_list and isinstance(distances_list, list) and distances_list[0] and isinstance(distances_list[0], list)):
                        continue
                    
                    if len(documents_list[0]) != len(distances_list[0]):
                        logging.warning(f"Mismatch in length between documents ({len(documents_list[0])}) and distances ({len(distances_list[0])}) for collection {c['id']}. Skipping this collection.")
                        continue
                    
                    for dist, d in zip(distances_list[0], documents_list[0]):
                        if isinstance(dist, (int, float)) and isinstance(d, str):
                            hits.append((dist, cc.convert(d)))
                        else:
                            logging.warning(f"Invalid data type in ChromaDB result for collection {c['id']}. Distance type: {type(dist)}, Document type: {type(d)}. Skipping.")
                
                yield from send_status(f'⏳ 搜尋完成 ({time.time()-t0:.2f}s)')
            except requests.exceptions.RequestException as e:
                yield from send_status(f'⚠️ 搜尋失敗: {e}')
                if 'q_response' in locals():
                    logging.error(f"Failed response from ChromaDB: {q_response.text}")
                return
            except Exception as e:
                logging.exception("An error occurred during search processing.")
                yield from send_status(f'⚠️ 搜尋處理錯誤: {e}')
                return
                
            response_content = ""
            if not hits:
                yield from send_status('💡 沒有找到相關資訊')
                response_content = "沒有找到相關資訊。"
            else:
                try:
                    if not isinstance(top_n, int) or top_n <= 0:
                        top_n = 5
                        logging.warning(f"Invalid top_n value, resetting to default: {top_n}")

                    snippet = "\n\n".join([d for _, d in sorted(hits)[:top_n]])
                except Exception as e:
                    logging.exception(f"An error occurred while sorting or slicing hits list. top_n: {top_n}, hits: {hits}")
                    yield from send_status(f'⚠️ 處理搜尋結果時發生錯誤: {e}')
                    return

                prompt = (f"以下是資料庫中與「{query}」相關的紀錄：\n{snippet}\n\n請以繁體中文整理重點摘要，回答我「{query}」這個問題。如果內容無法回答問題，請直接說「沒有找到相關資訊」。")
                final_messages = [{"role":"system","content":"你是資料助理，只能根據下方片段回答。"}]
                for msg in chat_history:
                    if not isinstance(msg, dict) or 'role' not in msg or 'content' not in msg:
                        logging.warning(f"Invalid message in chat_history, skipping: {msg}")
                        continue
                    final_messages.append({"role": msg['role'], "content": msg['content']})
                final_messages.append({"role": "user", "content": prompt})

                try:
                    resp_payload = {"model": vllm_api_name, "messages": final_messages, "stream": True}
                    with requests.post(f"{vllm_url}/chat/completions", json=resp_payload, stream=True) as resp:
                        resp.raise_for_status()
                        for chunk in resp.iter_content(chunk_size=None):
                            if chunk:
                                try:
                                    json_chunk = chunk.decode('utf-8').split('data: ')[1].strip()
                                    data_chunk = json.loads(json_chunk)
                                    delta = data_chunk['choices'][0]['delta']
                                    if 'content' in delta:
                                        response_content += delta['content']
                                        yield from send_status(cc.convert(delta['content']), status_type="text_chunk")
                                except (json.JSONDecodeError, IndexError):
                                    continue
                except requests.exceptions.RequestException as e:
                    yield from send_status(f'⚠️ 最終回答失敗: {e}')
            
            translated_content = ""
            if target_lang and target_lang != 'zh-tw' and response_content and response_content != "沒有找到相關資訊。":
                yield from send_status(f'⏳ 翻譯中 ({time.time()-t0:.2f}s)')
                try:
                    translation_prompt = f"請將這段文字翻譯成 {target_lang}。只回傳翻譯結果，不要額外文字。\n\n{response_content}"
                    payload = {"contents": [{"role": "user", "parts": [{"text": translation_prompt}]}]}
                    translate_resp = requests.post(f"{GEMINI_API_URL}?key={API_KEY}", json=payload)
                    translate_resp.raise_for_status()
                    translated_content = translate_resp.json()["candidates"][0]["content"]["parts"][0]["text"]
                    response_content = translated_content
                    yield from send_status(f'⏳ 翻譯完成 ({time.time()-t0:.2f}s)')
                except requests.exceptions.RequestException as e:
                    yield from send_status(f'⚠️ 翻譯失敗: {e}')

            yield from send_status('✅ 全部完成')
            
            yield from send_status(json.dumps({
                'response_content': response_content,
                'lang': target_lang if target_lang != 'zh-tw' else None
            }), status_type="complete")

            if response_content:
                chatrooms = load_chatrooms()
                if room_id not in chatrooms:
                    chatrooms[room_id] = {'name': f'房間: {room_id}', 'history': []}
                
                chatrooms[room_id]['history'].append({'role': 'user', 'content': query})
                if response_content.strip() != '沒有找到相關資訊':
                    chatrooms[room_id]['history'].append({'role': 'assistant', 'content': response_content})
                save_chatrooms(chatrooms)

        except requests.exceptions.RequestException as e:
            yield from send_status(f'⚠️ 伺服器請求失敗: {e}')
        except (KeyError, IndexError) as e:
            yield from send_status(f'⚠️ 模型回應或資料結構錯誤: {e}')
        except Exception as e:
            logging.exception("An unknown error occurred.")
            yield from send_status(f'⚠️ 未知錯誤: {e}')
            
    return Response(generate(query, top_n, target_lang, model_k, room_id), mimetype='text/event-stream')


@app.route("/export", methods=["POST"])
def export():
    if not LIBRARIES_AVAILABLE:
        return "Missing python-docx or python-pptx library. Please install them.", 500

    data = request.json
    content = data.get("content", "沒有內容可匯出")
    export_format = data.get("format", "word")
    query = data.get("query", "匯出內容")

    if export_format == "word":
        doc = Document()
        doc.add_heading(f"RAG 資訊匯出 - {query}", 0)
        doc.add_paragraph(content)

        file_stream = io.BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)

        return send_file(
            file_stream,
            as_attachment=True,
            download_name='rag_export.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )
    elif export_format == "ppt":
        prs = Presentation()
        content_slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(content_slide_layout)
        title = slide.shapes.title
        body = slide.placeholders[1]

        title.text = f"RAG 資訊匯出 - {query}"

        paragraphs = content.split('\n')
        tf = body.text_frame
        tf.clear()
        for i, p_text in enumerate(paragraphs):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = p_text
            p.level = 0

        file_stream = io.BytesIO()
        prs.save(file_stream)
        file_stream.seek(0)

        return send_file(
            file_stream,
            as_attachment=True,
            download_name='rag_export.pptx',
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation'
        )

    return "Unsupported format", 400

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=6003, debug=True)
