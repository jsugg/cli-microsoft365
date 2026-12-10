import base64
import json
import os
import sys


def claims(token):
    payload = token.split('.')[1]
    payload += '=' * (-len(payload) % 4)
    return json.loads(base64.urlsafe_b64decode(payload))


def main():
    if len(sys.argv) != 2:
        sys.exit('usage: write-session.py SESSION_FILE < run-code-output')
    out_path = os.path.expanduser(sys.argv[1])
    raw = sys.stdin.read().strip()
    try:
        data = json.loads(raw)
    except ValueError:
        sys.exit('Input is not JSON.')
    if isinstance(data, str):
        data = json.loads(data)
    if data.get('error'):
        sys.exit(data['error'])
    tokens = []
    account = None
    for row in data.get('tokens', []):
        c = claims(row['accessToken'])
        account = account or c.get('upn') or c.get('unique_name')
        tokens.append({'resource': row['resource'], 'accessToken': row['accessToken'], 'expiresOn': c['exp']})
        print(f"{row['resource']}: {c.get('upn')} expires {c['exp']} scopes {c.get('scp', '')}")
    if not tokens:
        sys.exit('No tokens found.')
    os.makedirs(os.path.dirname(out_path) or '.', mode=0o700, exist_ok=True)
    fd = os.open(out_path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, 'w') as f:
        json.dump({'account': account, 'tokens': tokens}, f)
    os.chmod(out_path, 0o600)
    print(f'Saved to {out_path}')


if __name__ == '__main__':
    main()
