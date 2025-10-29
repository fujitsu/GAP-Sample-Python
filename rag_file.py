"""
Generative AI Platform でファイルを用いたRAG操作を行うサンプルコード。

このサンプルコードは、ローカルファイルをアップロードしてRAGを登録し、チャットの回答精度を向上させます。

以下の機能が含まれています。

- 7.2.1. 社内文書ファイルを指定して RAG を登録する(Upload Files / Create Retriever / Embedding Files): 指定されたファイルをアップロードしてRAGを登録
- 7.2.2. ファイルからの情報アップロードを確認する(File List): アップロードされたファイル情報を確認
- 7.2.3. RAG データへの変換終了を確認する(Retriever List): RAGデータへの変換完了を確認
- 7.2.4. RAG を指定した新規チャットを作成する(Add Chat): RAGを指定したチャットルームを作成
- 7.2.5. RAG で回答精度が向上した回答を取得する(Add Chat Messages / Create Next AI Message): RAGを用いたチャットルームで会話を行う
"""

import requests
import msal
import json
import mimetypes
import os
import time
import urllib3
from dotenv import load_dotenv


class GAPClient:

    def __init__(self, tenant_name, client_id, endpoint):
        self.tenant_name = tenant_name
        self.client_id = client_id
        self.endpoint = endpoint
        self.authority = f"https://{tenant_name}.b2clogin.com/{tenant_name}.onmicrosoft.com/b2c_1_fjcloud_genai_susi"
        self.scopes = []
        self.access_token_cache = msal.SerializableTokenCache()
        self.client = msal.PublicClientApplication(
            client_id, authority=self.authority, token_cache=self.access_token_cache
        )
        self.access_token = self._get_access_token()
        self.headers = {
            "accept": "application/json",
            "Content-Type": "application/json",
            "Authorization": f"Bearer {self.access_token}",
        }

    def _get_access_token(self):
        result = None
        accounts = self.client.get_accounts()
        if accounts:
            result = self.client.acquire_token_silent(self.scopes, accounts[0])
        else:
            result = self.client.acquire_token_interactive(
                self.scopes, prompt="select_account"
            )
        return result["id_token"]

    def add_chat(
        self,
        name,
        model="cohere.command-r-plus-fujitsu",
        chat_template_id="builtin.chat",
        retriever_ids=[],
    ):
        if len(retriever_ids) > 0:
            chat_template_id = "builtin.document_combine"

        url = f"{self.endpoint}/api/v1/chats"
        body = {
            "name": name,
            "chat_template_id": chat_template_id,
            "retriever_ids": retriever_ids,
            "model": model,
        }
        response = requests.post(url, headers=self.headers, json=body, verify=False)
        response.raise_for_status()
        return response.json()

    def list_chats(self):
        url = f"{self.endpoint}/api/v1/chats"
        response = requests.get(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def add_chat_messages(self, chat_id, message):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}/messages"
        body = {"role": "user", "content": message}
        response = requests.post(url, headers=self.headers, json=body, verify=False)
        response.raise_for_status()
        return response.json()

    def create_next_ai_message(self, chat_id):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}/messages/createNextAiMessage"
        response = requests.post(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def remove_last_message(self, chat_id):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}/messages/removeLastMessage"
        response = requests.post(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def get_chat_messages(self, chat_id):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}/messages"
        response = requests.get(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def delete_chat(self, chat_id):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}"
        response = requests.delete(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def get_chat(self, chat_id):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}"
        response = requests.get(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def update_chat(self, chat_id, updated_settings):
        url = f"{self.endpoint}/api/v1/chats/{chat_id}"
        response = requests.put(
            url, headers=self.headers, json=updated_settings, verify=False
        )
        response.raise_for_status()
        return response.json()

    def add_file_from_url(self, name, file_url):
        url = f"{self.endpoint}/api/v1/files/from-url"
        body = f'{{"params":[{{"name":"{name}", "url":"{file_url}"}}]}}'
        multipart_data = {"body": (None, body, "application/json")}

        headers = {"Authorization": f"Bearer {self.access_token}"}

        response = requests.post(
            url, headers=headers, files=multipart_data, verify=False
        )
        response.raise_for_status()
        return response.json()

    def create_retriever(self, name):
        url = f"{self.endpoint}/api/v1/retrievers"
        body = {"name": name}
        response = requests.post(url, headers=self.headers, json=body, verify=False)
        response.raise_for_status()
        return response.json()

    def embedding_files(self, retriever_id, file_ids):
        url = f"{self.endpoint}/api/v1/retrievers/{retriever_id}/process/embeddings"
        body = {"file_ids": file_ids}
        response = requests.post(url, headers=self.headers, json=body, verify=False)
        response.raise_for_status()
        return response.json()

    def file_list(self):
        url = f"{self.endpoint}/api/v1/files"
        response = requests.get(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def retriever_list(self):
        url = f"{self.endpoint}/api/v1/retrievers"
        response = requests.get(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()

    def upload_files(self, file_path, name=None):
        url = f"{self.endpoint}/api/v1/files"
        headers = {"Authorization": f"Bearer {self.access_token}"}

        allowed_extensions = {
            ".txt",
            ".pdf",
            ".docx",
            ".pptx",
            ".html",
            ".md",
            ".csv",
            ".xlsx",
        }

        try:
            with open(file_path, "rb") as file:
                file_content = file.read()
        except FileNotFoundError:
            raise FileNotFoundError(f"File not found: {file_path}")

        if name is None:
            name = os.path.basename(file_path)
        file_ext = os.path.splitext(name)[1].lower()
        if file_ext not in allowed_extensions:
            raise ValueError(f"Unsupported file type: {file_ext}")
        content_type = mimetypes.guess_type(name)[0]
        if content_type is None:
            raise ValueError(f"Could not determine Content-Type for file: {name}")

        files = {
            "files": (name, file_content, content_type),
            "body": (
                None,
                json.dumps({"params": [{"name": name}]}),
                "application/json",
            ),
        }

        response = requests.post(url, headers=headers, files=files, verify=False)
        response.raise_for_status()
        return response.json()

    def delete_file(self, file_id):
        url = f"{self.endpoint}/api/v1/files/{file_id}"
        respponse = requests.delete(url, headers=self.headers, verify=False)
        respponse.raise_for_status()
        return respponse.json()

    def delete_retriever(self, retreiver_id):
        url = f"{self.endpoint}/api/v1/retrievers/{retreiver_id}"
        response = requests.delete(url, headers=self.headers, verify=False)
        response.raise_for_status()
        return response.json()


if __name__ == "__main__":
    load_dotenv()
    tenant_name = os.getenv("TENANT_NAME")
    client_id = os.getenv("CLIENT_ID")
    endpoint = f"https://{tenant_name}.generative-ai-platform.cloud.global.fujitsu.com"

    client = GAPClient(tenant_name, client_id, endpoint)
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    # --- 7.2.1. 社内文書ファイルを指定して RAG を登録する ---
    upload_file_path = "./利用者マニュアル_抜粋.pdf"
    uploaded_file = client.upload_files(file_path=upload_file_path)
    file_id = uploaded_file["results"][0]["id"]
    print(f"Uploaded file: {upload_file_path}, ID: {file_id}")

    retriever = client.create_retriever(name="gap-manual-retriever")
    retriever_id = retriever["id"]
    print(f"Created retriever: gap-manual-retriever, ID: {retriever_id}")

    embedding_result = client.embedding_files(
        retriever_id=retriever_id, file_ids=[file_id]
    )
    print(f"Started embedding process: {embedding_result}")

    # --- 7.2.2. ファイルからの情報アップロードを確認する ---
    files = client.file_list()
    print("Uploaded files:")
    for f in files["results"]:
        if f["id"] == file_id:  # アップロードしたファイルの情報のみ表示
            print(
                f"- {f['name']}, ID: {f['id']}, Content-Type: {f.get('content_type', 'N/A')}"
            )

    # --- 7.2.3. RAG データへの変換終了を確認する ---
    while True:
        retrievers = client.retriever_list()
        if any(r.get("id") == retriever_id for r in retrievers["results"]):
            print(f"Retriever processing completed: {retriever_id}")
            break
        else:
            print("Retriever processing... (waiting for retriever to appear)")
            time.sleep(5)

    # --- 7.2.4. RAG を指定した新規チャットを作成する ---
    chat = client.add_chat(name="RAG File Test", retriever_ids=[retriever_id])
    chat_id = chat["id"]
    print(f"Created chat with RAG: RAG File Test, ID: {chat_id}")

    # --- 7.2.5. RAG で回答精度が向上した回答を取得する ---
    user_message = "Generative AI Platformとは何か教えてください。"
    client.add_chat_messages(chat_id, user_message)
    ai_response = client.create_next_ai_message(chat_id)
    print(f"AI response:\n {json.dumps(ai_response, indent=2, ensure_ascii=False)}")
