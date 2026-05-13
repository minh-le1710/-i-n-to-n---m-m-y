# Mini-project demo notes

## Deployed resources

- Resource group: `rg-cc-mini-project`
- Storage account: `stcc05115199`
- Function app: `func-cc-mini-05115199`
- Queue: `sensor-ingest`
- Table: `SensorReadings`

## Base URL

- `https://func-cc-mini-05115199.azurewebsites.net/api`

## Endpoints

- `GET /health`
- `POST /readings`
- `GET /readings/recent?limit=10`
- `GET /readings/summary?limit=20`

## Demo da thuc hien

Da gui 3 mau du lieu cam bien:

1. `sensor-lab-01` - `31.2 C`, `65.4%`
2. `sensor-lab-02` - `36.1 C`, `81.7%` -> `warning`
3. `sensor-lab-01` - `29.4 C`, `59.3%`

## Ket qua tong hop

- `totalReadings`: `3`
- `averageTemperature`: `32.23`
- `averageHumidity`: `68.8`
- `warningCount`: `1`
- `sensors`: `sensor-lab-01`, `sensor-lab-02`

## File minh chung

- Demo output JSON: [demo-output.json](</C:/Android Hybird App/Điện toán đám mây/mini-project-azure-functions/demo-output.json>)
- Source code root: [mini-project-azure-functions](</C:/Android Hybird App/Điện toán đám mây/mini-project-azure-functions>)

## Lenh xoa resource sau khi demo xong

```powershell
.\scripts\destroy-azure-resources.ps1 -ResourceGroupName rg-cc-mini-project
```
