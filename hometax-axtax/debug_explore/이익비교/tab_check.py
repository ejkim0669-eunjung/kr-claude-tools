# 읽기만: 9333 크롬 탭마다 1+1 을 물어 5초 안에 답하는지 (응답 없는 탭 찾기, 표준 라이브러리만)
import json,socket,os,base64,urllib.request,struct,sys
sys.stdout.reconfigure(encoding="utf-8")
def ask(url):
    path=url.split("9333",1)[1]; s=socket.create_connection(("127.0.0.1",9333),5); s.settimeout(5)
    s.sendall(f"GET {path} HTTP/1.1\r\nHost: 127.0.0.1:9333\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Key: {base64.b64encode(os.urandom(16)).decode()}\r\nSec-WebSocket-Version: 13\r\n\r\n".encode())
    try:
        while b"\r\n\r\n" not in s.recv(4096): pass
        m=b'{"id":1,"method":"Runtime.evaluate","params":{"expression":"1+1"}}'
        s.sendall(bytes([0x81,0x80|len(m)])+b"\0\0\0\0"+m); return b'"id":1' in s.recv(4096)
    except socket.timeout: return False
    finally: s.close()
for t in json.load(urllib.request.urlopen("http://127.0.0.1:9333/json",timeout=5)):
    if "webSocketDebuggerUrl" in t: print("응답" if ask(t["webSocketDebuggerUrl"]) else "★무응답",t["type"],t["id"][:6],t["title"][:45],t["url"].split("?")[0][:80])
