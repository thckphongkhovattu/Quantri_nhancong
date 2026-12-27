// Ghép src/Css.html và src/Java.html vào src/Index.html, ghi ra public/index.html cho Cloudflare.
// wrangler.jsonc tự chạy file này trước mỗi lần triển khai. Apps Script không dùng: bên đó hàm nhung_ trong Code.gs làm việc này.
import { cpSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';

const doc = ten => readFileSync(new URL(`./src/${ten}.html`, import.meta.url), 'utf8');
const dem = (chu, mau) => chu.split(mau).length - 1;

const trang = doc('Index').replace(/<\?!=\s*nhung_\('(\w+)'\)\s*\?>/g, (_, ten) => doc(ten));

// Dán thiếu hoặc dán chồng hai lần thì dừng, web giữ nguyên bản đang chạy
for (const [mau, ten] of [['<!DOCTYPE html>', 'Index.html'], ['<style>', 'Css.html'], ['</style>', 'Css.html'], ['<script>', 'Java.html'], ['</script>', 'Java.html']])
  if (dem(trang, mau) !== 1) throw new Error(`${ten}: cần đúng một ${mau}, đang có ${dem(trang, mau)}. File bị dán thiếu hoặc dán chồng hai lần.`);

// Icon, nền đăng nhập và khai báo cài đặt ứng dụng
for (const ten of ['manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-day-512.png', 'icon-iphone-180.png', 'tab-32.png', 'tab-48.png', 'nen-dang-nhap.webp'])
  if (!existsSync(new URL(`./anh/${ten}`, import.meta.url))) throw new Error(`Thiếu file anh/${ten}. Tải cả thư mục anh lên GitHub.`);

mkdirSync(new URL('./public/', import.meta.url), { recursive: true });
writeFileSync(new URL('./public/index.html', import.meta.url), trang);
cpSync(new URL('./anh/', import.meta.url), new URL('./public/anh/', import.meta.url), { recursive: true });
console.log(`Đã ghép public/index.html, ${Math.round(Buffer.byteLength(trang) / 1024)} KB`);
