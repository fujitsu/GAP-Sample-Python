"""
Generative AI Platform で登録済みRAG情報を更新するサンプルコード。

このサンプルコードは、URLまたはファイルを用いて登録済みのRAG情報を更新します。

以下の機能が含まれています。

- 7.3.1. URL の情報で RAG を更新する(Delete File, Add File From Url, Delete Retriever, Create Retriever, Embedding Files): 指定されたURLでRAG情報を更新
- 7.3.2. 社内文書ファイルの内容でRAGを更新する(Delete File, Upload Files, Delete Retriever, Create Retriever, Embedding Files): 指定されたファイルでRAG情報を更新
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

    def update_rag_with_url(client, file_id, retriever_id, file_url):
        """URLでRAGを更新する"""
        # --- 7.3.1. URL の情報で RAG を更新する ---
        # Step1: Delete Fileでファイルを削除
        client.delete_file(file_id)
        print(f"Deleted file: {file_id}")

        # Step2: Add File From Urlで新しいURLを追加
        new_file = client.add_file_from_url(name="Updated Website", file_url=file_url)
        new_file_id = new_file["results"][0]["id"]
        print(f"Added file from URL: {file_url}, ID: {new_file_id}")

        # Step3: 既存のRetrieverに新しいURL追加
        client.embedding_files(retriever_id=retriever_id, file_ids=[new_file_id])
        print("Embedding files...")

        while True:
            retrievers = client.retriever_list()
            if any(r.get("id") == retriever_id for r in retrievers["results"]):
                print(f"Retriever processing completed: {retriever_id}")
                break
            else:
                print("Retriever processing... (waiting for retriever to appear)")
                time.sleep(5)

        return retriever_id, new_file_id

    def update_rag_with_file(client, file_id, retriever_id, file_path):
        """ファイルでRAGを更新する"""
        # --- 7.3.2. 社内文書ファイルの内容でRAGを更新する ---
        # Step1: Delete Fileでファイルを削除
        client.delete_file(file_id)
        print(f"Deleted file: {file_id}")

        # Step2: Upload Filesで新しいファイルをアップロード
        new_file = client.upload_files(file_path=file_path)
        new_file_id = new_file["results"][0]["id"]
        print(f"Uploaded file: {file_path}, ID: {new_file_id}")

        # Step3: 既存のRetrieverに新しいファイル追加
        client.embedding_files(retriever_id=retriever_id, file_ids=[new_file_id])
        print("Embedding files...")

        while True:
            retrievers = client.retriever_list()
            if any(r.get("id") == retriever_id for r in retrievers["results"]):
                print(f"Retriever processing completed: {retriever_id}")
                break
            else:
                print("Retriever processing... (waiting for retriever to appear)")
                time.sleep(5)
        return retriever_id

    # --- 事前準備：ファイルとRetrieverを作成 ---
    initial_file = client.add_file_from_url(
        name="Fujitsu Website", file_url="https://global.fujitsu/ja-jp/about/overview"
    )
    initial_file_id = initial_file["results"][0]["id"]

    initial_retriever = client.create_retriever(name="Initial Retriever")
    initial_retriever_id = initial_retriever["id"]

    client.embedding_files(
        retriever_id=initial_retriever_id, file_ids=[initial_file_id]
    )
    while True:
        retrievers = client.retriever_list()
        if any(r.get("id") == initial_retriever_id for r in retrievers["results"]):
            print(f"Initial retriever processing completed: {initial_retriever_id}")
            break
        else:
            print("Initial retriever processing... ")
            time.sleep(5)

    # --- 7.3.1. URL の情報で RAG を更新する ---
    print("Updating RAG with URL...")
    updated_retriever_id_url, url_file_id = update_rag_with_url(
        client,
        initial_file_id,
        initial_retriever_id,
        "https://pr.fujitsu.com/jp/news/2025/02/13.html",
    )

    # --- 7.3.2. 社内文書ファイルの内容でRAGを更新する ---
    print("Updating RAG with file...")
    updated_retriever_id_file = update_rag_with_file(
        client, url_file_id, updated_retriever_id_url, "./利用者マニュアル_抜粋.pdf"
    )

    # リトリーバー一覧を表示
    retrievers = client.retriever_list()
    print(f"Retriever List: {json.dumps(retrievers, indent=2, ensure_ascii=False)}")
