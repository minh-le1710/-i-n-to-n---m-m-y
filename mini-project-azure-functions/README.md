# Azure Functions Mini-Project

Mini-project nay hien thuc mot backend `serverless` theo huong `event-driven` cho du lieu moi truong cam bien:

`HTTP API -> Azure Storage Queue -> Azure Function (queue trigger) -> Azure Table Storage`

## Muc tieu

- Nhan du lieu nhiet do/do am tu cam bien qua HTTP
- Xu ly bat dong bo qua Queue de de scale
- Luu du lieu vao Table Storage
- Cung cap API de xem du lieu gan nhat va tong hop thong ke

## Kien truc

1. `POST /api/readings`
   - Nhan JSON tu cam bien
   - Kiem tra du lieu
   - Day thong diep vao Queue
2. `processSensorReading`
   - Queue trigger doc thong diep
   - Luu vao `Azure Table Storage`
3. `GET /api/readings/recent`
   - Lay du lieu gan nhat
4. `GET /api/readings/summary`
   - Tinh tong hop so luong mau, trung binh nhiet do, trung binh do am
5. `GET /api/health`
   - Kiem tra app da chay chua

## Cau truc thu muc

- `src/functions/`: cac Azure Functions
- `src/lib/`: helper cho validate, storage, summary, HTTP response
- `scripts/create-azure-resources.ps1`: tao resource tren Azure
- `scripts/deploy.ps1`: deploy code len Azure Functions
- `scripts/demo.ps1`: goi API de tao demo
- `scripts/destroy-azure-resources.ps1`: xoa resource group sau khi demo xong
- `test/`: test logic muc tieu

## API mau

### 1. Gui du lieu cam bien

```json
POST /api/readings
{
  "sensorId": "sensor-lab-01",
  "temperature": 31.2,
  "humidity": 66.5,
  "pressure": 1009.8,
  "location": "Lab A"
}
```

### 2. Lay du lieu gan nhat

```text
GET /api/readings/recent?limit=10
GET /api/readings/recent?sensorId=sensor-lab-01&limit=5
```

### 3. Lay tong hop

```text
GET /api/readings/summary
GET /api/readings/summary?sensorId=sensor-lab-01
```

## Chay test

```powershell
npm install
npm test
```

## Tao resource va deploy

```powershell
.\scripts\create-azure-resources.ps1
.\scripts\deploy.ps1 -ResourceGroupName <resource-group> -FunctionAppName <function-app-name>
.\scripts\demo.ps1 -FunctionAppName <function-app-name>
.\\scripts\\destroy-azure-resources.ps1 -ResourceGroupName <resource-group>
```

## Ghi chu cho report

- `serverless`: khong quan ly server truc tiep
- `event-driven`: queue trigger xu ly khi co thong diep moi
- `scale`: queue giup tach ingestion va persistence, de scale khi request tang
- `pay-per-use`: phu hop mini-project vi chi tra tien theo luot chay va tai nguyen su dung
