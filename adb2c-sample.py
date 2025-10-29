import msal
import requests
import urllib3
import json

tenant_name = 'gac64a63cc'
client_id = '<<CLIENT_ID>>'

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

print("sub:" + result['id_token_claims']['sub'] + "\n" +
    "iss:" + result['id_token_claims']['iss'] + "\n" +
    "name:" + result['id_token_claims']['name'] + "\n" +
    "emails:" + result['id_token_claims']['emails'][0] + "\n" +
    "token:" + result['id_token'])

api = f"https://{tenant_name}.generative-ai-platform.cloud.global.fujitsu.com/api/v1/models"
headers = {
    "Content-Type": "application/json",
    "Authorization": f"Bearer {result['id_token']}"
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