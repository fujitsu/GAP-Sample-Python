import msal
import requests
import urllib3
import json

# Azure AD B2Cの設定
tenant_name = '<<TENANT_NAME>>'
client_id = '<<CLIENT_ID>>'
client_secret = '<<CLIENT_SECRET>>'

authority = f'https://{tenant_name}.b2clogin.com/{tenant_name}.onmicrosoft.com/b2c_1_fjcloud_genai_susi'
scopes =  [f'https://{tenant_name}.onmicrosoft.com/{client_id}/.default'] 

app = msal.ConfidentialClientApplication(client_id, authority=authority, client_credential=client_secret)
result = app.acquire_token_for_client(scopes=scopes)

if "access_token" in result:
    print("Access token:", result["access_token"])
else:
    print("Error:", result.get("error"), result.get("error_description"))

api = f"https://{tenant_name}.generative-ai-platform.cloud.global.fujitsu.com/api/v1/chats"
headers = {
    "Content-Type": "application/json",
    "x-user": "application",
    "Authorization": f"Bearer {result['access_token']}"
}
print(api)
print(headers)
print("------------")

try:
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    response = requests.get(api, headers=headers, verify=False) #必要に応じて証明書チェックを無効化
    data = json.loads(response.text)
    print(json.dumps(data, indent=2))
except requests.exceptions.SSLError as e:
    print(f"SSL Error: {e}")
