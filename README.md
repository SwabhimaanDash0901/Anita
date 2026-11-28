# Anita Work Assistant

A local-first starter for uploading an Excel export, processing it in Spring Boot, and downloading the result.

## Requirements

- Java 17 or newer
- Node.js 20 or newer
- Maven (or use the Maven wrapper after generating one)

## Run locally

Start the API in one terminal:

```powershell
cd backend
mvn spring-boot:run
```

Start the React app in another terminal:

```powershell
cd frontend
npm install
npm run dev
```

Open the URL printed by Vite (usually http://localhost:5173). The API listens on http://localhost:8080.

The first processing rule intentionally leaves cell values unchanged. It validates and reads `.xlsx` or `.xls` files, then returns a downloadable `.xlsx` workbook. Replace `ExcelProcessingService.process` with Anita's actual transformation rules once they are defined.

Email and database support are intentionally not included in this first local milestone. Add those after the workbook transformation and email workflow are agreed.
