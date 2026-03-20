# EWS Landing Calendar

Лендинг с интеграцией календаря Exchange через EWS.

## Запуск

```bash
npm install
npm start
```

Откройте `http://localhost:3000` и заполните:
- `hostname` (например `mail.company.local` или полный URL),
- `login`,
- `password`,
- при необходимости `EWS path` (по умолчанию `/EWS/Exchange.asmx`).

## Что реализовано

- Простая landing-страница с формой подключения.
- Backend endpoint `POST /api/calendar/events`, который ходит в EWS SOAP.
- Загрузка событий из папки Calendar и отображение в месячной сетке.

## Важно

Текущая реализация использует Basic Auth для EWS.