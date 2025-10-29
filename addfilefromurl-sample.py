#pip install msal
import msal
import requests
import urllib3
import json


tenant_name = '<<TENANT_ID>>'   #ご契約識別子
client_id = '<<CLIENT_ID>>'     #クライアントID

authority = f'https://{tenant_name}.b2clogin.com/{tenant_name}.onmicrosoft.com/b2c_1_fjcloud_genai_susi'
access_token_cache = msal.SerializableTokenCache()
scopes =  []
client = msal.PublicClientApplication(client_id, authority=authority, token_cache=access_token_cache)
result = None
accouts = client.get_accounts()
if accouts:
    result = client.acquire_token_silent(scopes, accouts[0])
else:
    result = client.acquire_token_interactive(scopes, prompt='select_account')

api = f"https://{tenant_name}.generative-ai-platform.cloud.global.fujitsu.com/api/v1/files/from-url"
headers = {
    "Authorization": f"Bearer {result['id_token']}"
}
body = '{"params":[{"name":"fujitsu.html", "url":"https://global.fujitsu/ja-jp/about/overview"}]}'
multipart_data = {'body': (None, body, 'application/json')}

print(api)
print(headers)
print(body)
print("------------")

try:
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    response = requests.post(api, headers=headers, files=multipart_data, verify=False) #必要に応じて証明書チェックを無効化
    data = json.loads(response.text)
    print(json.dumps(data, indent=2))
except requests.exceptions.SSLError as e:
    print(f"SSL Error: {e}")