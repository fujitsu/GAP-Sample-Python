"""
Generative AI Platform でチャットの基本操作を行うサンプルコード。

このサンプルコードは、チャットルームの作成、選択、会話といった基本的なチャット操作を行います。

以下の機能が含まれています。

- 6.1.1. 新規チャットルームを作成する(Add Chat):指定された名前とモデルで新しいチャットルームを作成
- 6.1.2. チャットルームを選択する(List Chats):既存のチャットルームの一覧を取得
- 6.1.3. 会話を行う(Add Chat Messages):チャットルームにメッセージを送信
- 6.1.3. 会話を行う(Create Next Ai Message):AI からの応答を取得
"""

import requests
import msal
import json
import mimetypes
import os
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

    # --- 6.1.1. 新規チャットルームを作成する ---
    chat_name = "Chat Basic Test"
    chat = client.add_chat(name=chat_name)
    chat_id = chat["id"]
    print(f"Created chat:\n {json.dumps(chat, indent=2, ensure_ascii=False)}")

    # --- 6.1.2. チャットルームを選択する ---
    chats = client.list_chats()
    print("Available chats:")
    for c in chats:
        print(f"- {c['name']}, ID: {c['id']}")

    # --- 6.1.3. 会話を行う ---
    user_message = "こんにちは！ APIからの投稿です。"
    add_chat = client.add_chat_messages(chat_id, user_message)
    print(f"Sent message:\n {json.dumps(add_chat, indent=2, ensure_ascii=False)}")

    ai_response = client.create_next_ai_message(chat_id)
    print(f"AI response:\n {json.dumps(ai_response, indent=2, ensure_ascii=False)}")
