import os
import sys
import time
import urllib.parse
import jwt
import requests


def get_access_token(client_id: str, client_secret: str, service_account: str, private_key: str) -> str:
    now = int(time.time())
    payload = {
        "iss": client_id,
        "sub": service_account,
        "iat": now,
        "exp": now + 3600,
    }
    assertion = jwt.encode(payload, private_key, algorithm="RS256")
    resp = requests.post(
        "https://auth.worksmobile.com/oauth2/v2.0/token",
        data={
            "assertion": assertion,
            "grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer",
            "client_id": client_id,
            "client_secret": client_secret,
            "scope": "bot",
        },
        timeout=15,
    )
    resp.raise_for_status()
    return resp.json()["access_token"]


def send_message(bot_id: str, user_id: str, access_token: str, text: str) -> None:
    encoded_user = urllib.parse.quote(user_id, safe="")
    url = f"https://www.worksapis.com/v1.0/bots/{bot_id}/users/{encoded_user}/messages"
    resp = requests.post(
        url,
        headers={
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json",
        },
        json={"content": {"type": "text", "text": text[:2000]}},
        timeout=15,
    )
    resp.raise_for_status()


def main() -> None:
    message = " ".join(sys.argv[1:]).strip() or os.environ.get("NOTIFY_MESSAGE", "").strip()
    if not message:
        print("알림 메시지가 비어 있어 전송을 건너뜁니다.")
        return

    client_id = os.environ["NAVER_WORKS_CLIENT_ID"].strip()
    client_secret = os.environ["NAVER_WORKS_CLIENT_SECRET"].strip()
    service_account = os.environ["NAVER_WORKS_SERVICE_ACCOUNT"].strip()
    private_key = os.environ["NAVER_WORKS_PRIVATE_KEY"].replace("\\n", "\n").strip()
    bot_id = os.environ["NAVER_WORKS_BOT_ID"].strip()
    user_id = os.environ["NAVER_WORKS_USER_ID"].strip()

    token = get_access_token(client_id, client_secret, service_account, private_key)
    send_message(bot_id, user_id, token, message)
    print("네이버웍스 알림 전송 완료")


if __name__ == "__main__":
    main()
