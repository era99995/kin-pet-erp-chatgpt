KIN PET ERP - HUONG DAN KHOI TAO GOOGLE APPS SCRIPT
===================================================

Tai lieu nay danh cho viec tao moi / cai dat lai web app KinPet tu source code trong repository.
Code hien tai nam trong nhanh: optimizing

1. CAC FILE CAN CO TRONG DU AN APPS SCRIPT
------------------------------------------
- Code.gs       : backend, xu ly du lieu va nghiep vu.
- Index.html    : giao dien ERP.
- Public.html   : giao dien cong khai lich xep ca.
- appsscript.json: cau hinh Apps Script, OAuth scopes, Advanced Service va Web App.

Du an Apps Script nen duoc tao truc tiep tu Google Sheet se dung lam co so du lieu (Extensions > Apps Script),
de SpreadsheetApp.getActiveSpreadsheet() tro dung vao file Google Sheet do.

2. CAU HINH MANIFEST appsscript.json
------------------------------------
- Bat Project Settings > Show 'appsscript.json' manifest file in editor.
- Copy TOAN BO noi dung file appsscript.json trong repository vao manifest cua Apps Script.
- Manifest trong repository da bao gom:
  + Mui gio Asia/Ho_Chi_Minh.
  + Apps Script V8.
  + OAuth scopes: spreadsheets, drive, script.external_request.
  + Advanced Google Sheets API (Sheets v4).
  + Web App: executeAs USER_DEPLOYING, access ANYONE_ANONYMOUS.
- Neu ban sua lai quyen hoac dich vu, can giu cac muc tren; khong tao hai muc oauthScopes.

3. BAT DICH VU GOOGLE SHEETS API
--------------------------------
- Trong Apps Script Editor, tai muc Services nhan dau +.
- Chon Google Sheets API, Version v4, Identifier Sheets, sau do nhan Add.
- Viec nay khai bao Advanced Service Sheets v4 trong du an.
- Chuc nang xoa nhieu dong cua ban cung goi Google Sheets API qua UrlFetchApp.
  Vi vay Google Sheets API phai duoc enable trong Cloud project gan voi Apps Script.
- Neu Apps Script dung Default Cloud Project va ban khong co quyen vao Google Cloud Console,
  thu them Sheets API tu muc Services nhu tren. Neu van bao API disabled / 403, can chu project
  hoac quan tri vien cap quyen/bat API trong dung Cloud project; khong tao project moi tuy tien.

4. CAC HAM CAN CHAY KHI KHOI TAO
--------------------------------
A. setup() - BAT BUOC CHAY MOT LAN KHI TAO CO SO DU LIEU MOI
- Chon ham setup trong danh sach function cua Apps Script va nhan Run.
- Cap quyen khi Google hien hop thoai.
- Ham tao cac sheet ban dau neu chua ton tai:
  QuanLy, NVThang, GiaoDich, XepCa, CongKhai, CauHinh.
- Ham tao cau hinh TyLeTia mac dinh neu chua co.
- Ham tao SALT trong Script Properties neu chua co.
- Ham tao tai khoan quan tri mac dinh neu sheet QuanLy chua co du lieu:
  Tai khoan: admin
  PIN mac dinh: 1234
- DANG NHAP LAN DAU VA DOI PIN NGAY. Khong de tai khoan/PIN mac dinh tren moi truong that.
- setup() khong phai ham reset. Khong xoa sheet/dong du lieu da co, nhung chi nen chay khi khoi tao
  hoac khi can bo sung cac sheet he thong bi thieu. Khong chay lap lai khong can thiet.

B. authorizeBulkDeleteApi() - CAN CHAY DE KIEM TRA QUYEN XOA THEO LO
- Chay sau khi da khai bao OAuth scopes va bat Google Sheets API.
- Ham chi doc spreadsheetId tu Sheets API, khong sua/xoa du lieu.
- Ket qua mong doi:
  Da ket noi Google Sheets API thanh cong. Co the thu xoa hang loat.
- Neu gap HTTP 403 / SERVICE_DISABLED: kiem tra Sheets API da duoc bat trong dung Cloud project.
- Neu gap loi authorization: kiem tra scopes va chay lai ham, chap nhan cap quyen.

5. CAC SHEET DUOC TAO TU DONG KHI SU DUNG
-----------------------------------------
Mot so sheet khac duoc backend tao khi tinh nang tuong ung duoc su dung lan dau, vi du:
- BanHang: du lieu doanh so ban hang.
- HangHoa: danh muc san pham va ton kho.
- PhienTruyCap: theo doi phien dang nhap.
- NhatKyThaoTac: nhat ky thao tac.
Khong can tu tao thu cong neu code tu dong tao sheet khi can.

6. DEPLOY WEB APP
-----------------
- Chon Deploy > New deployment (lan dau) hoac Manage deployments > Edit (cap nhat ban dang dung).
- Chon loai Web app.
- Execute as: Me / User deploying (phu hop voi manifest USER_DEPLOYING).
- Who has access: Anyone (manifest ANYONE_ANONYMOUS). Ten hien thi co the khac nhau tuy giao dien Google.
- Deploy va cap nhat URL /exec cho nguoi dung.
- Moi lan cap nhat code, tao New version va Deploy lai deployment dang dung.
- Khong chia se URL /exec cong khai neu khong muon nguoi khac truy cap trang dang nhap.

7. THU TU KHOI TAO KHUYEN NGHI
------------------------------
1) Tao / mo Google Sheet lam co so du lieu.
2) Mo Extensions > Apps Script.
3) Dua Code.gs, Index.html, Public.html vao project.
4) Bat hien thi appsscript.json va thay noi dung bang file trong repository.
5) Them Google Sheets API v4 trong Services.
6) Luu project.
7) Chay setup() mot lan; cap quyen theo yeu cau.
8) Chay authorizeBulkDeleteApi(); xac nhan ket noi thanh cong.
9) Kiem tra sheet QuanLy va dang nhap admin / 1234; doi PIN ngay.
10) Deploy Web App theo muc 6.
11) Mo URL /exec, kiem tra dang nhap, cac module va thao tac ghi/xoa.

8. LUU Y AN TOAN VA VAN HANH
----------------------------
- Sao luu Google Sheet truoc khi cap nhat code hoac chay cac thao tac xoa hang loat.
- Khong xoa cac sheet he thong QuanLy, CauHinh, PhienTruyCap, NhatKyThaoTac neu khong biet ro tac dong.
- Khong cong khai file Google Sheet co du lieu kinh doanh cho nguoi khong co quyen.
- Web App dang cau hinh ANYONE_ANONYMOUS; can bao ve tai khoan, PIN va URL /exec.
- Khong xoa Script Properties SALT; neu mat SALT, cac PIN hash hien co se khong con khop.
- Chay setup() khong thay the viec khoi phuc backup va khong phai lenh reset du lieu.
- Sau khi doi manifest / OAuth scopes, co the can cap quyen lai va tao version deployment moi.

9. CAC HAM KHOI TAO / KIEM TRA CHINH
-----------------------------------
- setup()                    : tao cac sheet va du lieu he thong ban dau.
- authorizeBulkDeleteApi()   : kiem tra quyen truy cap Google Sheets API cho xoa hang loat.
- doGet(e)                   : diem vao Web App khi nguoi dung mo URL; KHONG chay thu cong de khoi tao.

Tai lieu duoc viet theo source code nhanh optimizing cua repository KinPet ERP.