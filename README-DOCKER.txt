ติดตั้งและรันด้วย Docker Compose

1) ติดตั้ง Docker Engine + Docker Compose plugin บนเครื่อง Server/NAS
2) แตก ZIP นี้เป็นโฟลเดอร์ แล้วเข้าโฟลเดอร์ที่มี compose.yaml
3) (แนะนำ) คัดลอก .env.example เป็น .env แล้วเปลี่ยน SECRET_KEY
4) สั่ง build และเปิดระบบ:

   docker compose up -d --build

5) เปิดใช้งานที่ http://IP-ของเครื่อง:5000
6) ดู log:

   docker compose logs -f

7) ปิดระบบ:

   docker compose down

ข้อมูลฐานข้อมูลเก็บที่ ./data/stations.db บนเครื่อง host ผ่าน volume ./data:/data
จึงยังอยู่แม้ลบหรือสร้าง container ใหม่ ห้ามลบโฟลเดอร์ data หากต้องการเก็บข้อมูล

อัปเดตโค้ด:
   docker compose down
   docker compose up -d --build

สำรองข้อมูล: หยุดระบบก่อน แล้วสำรองโฟลเดอร์ data ทั้งโฟลเดอร์

หมายเหตุ:
- ใช้พอร์ต 5000 (แก้ได้ใน compose.yaml)
- แผนที่ Leaflet/OpenStreetMap ต้องใช้อินเทอร์เน็ต
- หากมีฐานข้อมูล stations.db เดิม ให้นำไปวางไว้ใน ./data/stations.db ก่อนเริ่ม container
- ก่อนเปิดให้เข้าจากอินเทอร์เน็ต ควรตั้ง SECRET_KEY ใหม่ และวาง reverse proxy พร้อม HTTPS/ระบบยืนยันตัวตน
