#!/usr/bin/env python3
"""OneDrive（个人版）读写，给 GitHub Actions 用。只用 Python 标准库 + 系统自带的 openssl。

用法：
    python3 cloud/onedrive.py login                       # 设备码登录（一次性），刷新令牌加密存到 state/token.enc
    python3 cloud/onedrive.py download <云端路径> <本地文件>  # 例：travel/旅行计划.xlsx plan/旅行计划.xlsx
    python3 cloud/onedrive.py upload <本地文件> <云端路径>    # 只有云端没被别人改过才上传（按 .etag 判断）

环境变量：
    AZURE_CLIENT_ID  Azure 应用的“应用程序(客户端) ID”
    TOKEN_KEY        加密刷新令牌用的口令（仓库 Secret）
    NTFY_TOPIC       可选；登录时把验证码也推到手机
"""
import json
import os
import subprocess
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

AUTH = "https://login.microsoftonline.com/consumers/oauth2/v2.0"
GRAPH = "https://graph.microsoft.com/v1.0"
SCOPE = "Files.ReadWrite offline_access"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOKEN_FILE = os.path.join(ROOT, "state", "token.enc")


def die(msg):
    print("::error::" + msg)
    sys.exit(1)


def http(method, url, data=None, headers=None, form=None):
    body = None
    headers = dict(headers or {})
    if form is not None:
        body = urllib.parse.urlencode(form).encode()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
    elif data is not None:
        body = data
    req = urllib.request.Request(url, data=body, method=method, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return r.status, dict(r.headers), r.read()
    except urllib.error.HTTPError as e:
        return e.code, dict(e.headers), e.read()


# ---------- 刷新令牌加密存储 ----------
def _openssl(args, data):
    key = os.environ.get("TOKEN_KEY")
    if not key:
        die("缺少 TOKEN_KEY")
    r = subprocess.run(["openssl", "enc", "-aes-256-cbc", "-pbkdf2", "-iter", "200000", "-a", "-A", "-pass", "env:TOKEN_KEY"] + args,
                       input=data, capture_output=True)
    if r.returncode:
        die("令牌加解密失败：" + r.stderr.decode()[:200])
    return r.stdout


def save_refresh(token):
    os.makedirs(os.path.dirname(TOKEN_FILE), exist_ok=True)
    with open(TOKEN_FILE, "wb") as f:
        f.write(_openssl([], token.encode()))


def load_refresh():
    if not os.path.exists(TOKEN_FILE):
        die("还没登录：请先在 GitHub 上手动运行一次「OneDrive 登录」")
    with open(TOKEN_FILE, "rb") as f:
        return _openssl(["-d"], f.read()).decode()


def client_id():
    cid = os.environ.get("AZURE_CLIENT_ID")
    if not cid:
        die("缺少 AZURE_CLIENT_ID")
    return cid


def access_token():
    st, _, raw = http("POST", AUTH + "/token", form={
        "client_id": client_id(), "grant_type": "refresh_token", "refresh_token": load_refresh(), "scope": SCOPE})
    data = json.loads(raw or b"{}")
    if st != 200:
        die(f"刷新微软令牌失败（{data.get('error')}）：{data.get('error_description', '')[:200]}。需要重新运行「OneDrive 登录」")
    if data.get("refresh_token"):
        save_refresh(data["refresh_token"])  # 刷新令牌会轮换，存最新的
    return data["access_token"]


# ---------- 命令 ----------
def login():
    st, _, raw = http("POST", AUTH + "/devicecode", form={"client_id": client_id(), "scope": SCOPE})
    dc = json.loads(raw or b"{}")
    if st != 200:
        die(f"申请设备码失败：{dc}")
    msg = f"打开 {dc['verification_uri']} ，输入验证码 {dc['user_code']} ，用你的微软账号登录并同意授权（{dc['expires_in'] // 60} 分钟内有效）"
    print("=" * 60 + "\n" + msg + "\n" + "=" * 60, flush=True)
    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a") as f:
            f.write(f"## OneDrive 登录\n\n{msg}\n")
    if os.environ.get("NTFY_TOPIC"):
        http("POST", "https://ntfy.sh", data=json.dumps({"topic": os.environ["NTFY_TOPIC"], "title": "OneDrive 登录验证码",
             "message": msg, "click": dc["verification_uri"]}).encode(), headers={"Content-Type": "application/json"})
    deadline = time.time() + dc["expires_in"]
    interval = dc.get("interval", 5)
    while time.time() < deadline:
        time.sleep(interval)
        st, _, raw = http("POST", AUTH + "/token", form={
            "client_id": client_id(), "grant_type": "urn:ietf:params:oauth:grant-type:device_code", "device_code": dc["device_code"]})
        data = json.loads(raw or b"{}")
        if st == 200:
            save_refresh(data["refresh_token"])
            print("登录成功，令牌已加密保存。")
            return
        if data.get("error") == "slow_down":
            interval += 5
        elif data.get("error") != "authorization_pending":
            die(f"登录失败：{data.get('error')} {data.get('error_description', '')[:200]}")
    die("验证码过期了，请重新运行")


def item_url(remote):
    return f"{GRAPH}/me/drive/root:/{urllib.parse.quote(remote.strip('/'))}"


def download(remote, local):
    tok = access_token()
    st, _, raw = http("GET", item_url(remote), headers={"Authorization": "Bearer " + tok})
    meta = json.loads(raw or b"{}")
    if st != 200:
        die(f"找不到 OneDrive 文件 {remote}：{meta.get('error', {}).get('message', st)}")
    st, _, content = http("GET", meta["@microsoft.graph.downloadUrl"])
    if st != 200:
        die(f"下载失败：HTTP {st}")
    os.makedirs(os.path.dirname(os.path.abspath(local)), exist_ok=True)
    with open(local, "wb") as f:
        f.write(content)
    with open(local + ".etag", "w") as f:
        f.write(meta["eTag"])
    print(f"已下载 {remote}（修改于 {meta.get('lastModifiedDateTime')}，{len(content)} 字节）")


def upload(local, remote):
    tok = access_token()
    headers = {"Authorization": "Bearer " + tok, "Content-Type": "application/octet-stream"}
    etag_file = local + ".etag"
    if os.path.exists(etag_file):
        headers["If-Match"] = open(etag_file).read().strip()
    with open(local, "rb") as f:
        st, _, raw = http("PUT", item_url(remote) + ":/content", data=f.read(), headers=headers)
    if st == 412:
        conflict = local.replace(".xlsx", f".云端版本-{time.strftime('%Y%m%d-%H%M')}.xlsx")
        if os.path.exists(etag_file):
            os.remove(etag_file)
        download(remote, conflict)
        os.remove(conflict + ".etag")
        die(f"OneDrive 上的文件在这之后被改过，没有覆盖。云端版本已存为 {os.path.basename(conflict)}，请合并后再上传。")
    meta = json.loads(raw or b"{}")
    if st not in (200, 201):
        die(f"上传失败：HTTP {st} {meta.get('error', {}).get('message', '')}")
    with open(etag_file, "w") as f:
        f.write(meta["eTag"])
    print(f"已上传到 OneDrive：{remote}")


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "login":
        login()
    elif cmd == "download" and len(sys.argv) == 4:
        download(sys.argv[2], sys.argv[3])
    elif cmd == "upload" and len(sys.argv) == 4:
        upload(sys.argv[2], sys.argv[3])
    else:
        print(__doc__)
        sys.exit(2)
