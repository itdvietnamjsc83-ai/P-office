#!/usr/bin/env bash
# Đưa máy chủ cấp phép lên Cloudflare. Cần CLOUDFLARE_API_TOKEN (Workers Scripts: Edit, D1: Edit), CLOUDFLARE_ACCOUNT_ID, ADMIN_PASSWORD.
# Chạy lại nhiều lần được: cơ sở dữ liệu và khóa ký đã có thì giữ nguyên (đổi khóa ký làm mọi giấy phép đã cấp hỏng).
set -euo pipefail
cd "$(dirname "$0")/.."
[ "${#ADMIN_PASSWORD}" -ge 12 ] || { echo "Mật khẩu quản lý phải từ 12 ký tự"; exit 1; }
w() { npx --yes wrangler@4 "$@"; }
db() { w d1 list --json | jq -r '.[] | select(.name == "poffice-license") | .uuid'; }

ID=$(db)
if [ -z "$ID" ]; then w d1 create poffice-license > /dev/null; ID=$(db); fi
[ -n "$ID" ] || { echo "Không tạo được cơ sở dữ liệu"; exit 1; }
sed -i.bak "s/^database_id = .*/database_id = \"$ID\"/" wrangler.toml && rm -f wrangler.toml.bak
w d1 execute poffice-license --remote --yes --file schema.sql > /dev/null

w deploy | tee /tmp/deploy.log
# đọc danh sách trước rồi mới quyết định: lệnh lỗi thì dừng, không tạo nhầm khóa mới
SECRETS=$(w secret list --format json)
if ! jq -e 'any(.[]; .name == "SIGNING_KEY")' <<< "$SECRETS" > /dev/null; then node scripts/keys.mjs | w secret put SIGNING_KEY; fi
printf %s "$ADMIN_PASSWORD" | w secret put ADMIN_PASSWORD

URL=$(grep -oE 'https://[a-z0-9.-]+\.workers\.dev' /tmp/deploy.log | head -1)
KEY=$(curl -fsS --retry 8 --retry-delay 5 --retry-all-errors "$URL/api/key" | jq -r .key)
printf 'Trang quản lý: %s/admin\nPO_LICENSE_URL=%s\nPO_LICENSE_PUBKEY=%s\n' "$URL" "$URL" "$KEY" | tee -a "${GITHUB_STEP_SUMMARY:-/dev/null}"
node scripts/smoke.mjs "$URL"
