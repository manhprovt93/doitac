# doitac

- public/index.html    Giao diện (Cloudflare)
- src/worker.js        Phục vụ giao diện, chuyển /api sang Apps Script
- apps-script/         Code.gs và Index.html để lưu trong repo (dán vào Apps Script)

## Cài đặt
1. Apps Script: dán Code.gs, giữ file Index. Deploy > Manage deployments > Edit > New version.
   Execute as: Me. Who has access: Anyone.
2. Tạo repo GitHub PRIVATE, tải toàn bộ nội dung thư mục này lên (wrangler.jsonc nằm ở gốc repo).
3. Cloudflare > Workers & Pages > Create > Import a repository. Tên Worker: doitac.
   Build command: để trống. Deploy command: npx wrangler deploy.
4. Mở https://doitac.manhnt-vh.workers.dev

## Cập nhật
- Sửa giao diện: sửa public/index.html rồi push, Cloudflare tự deploy.
- Sửa Code.gs: phải dán vào Apps Script và deploy New version (GitHub không tự cập nhật Apps Script).
