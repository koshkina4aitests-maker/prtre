# EWS Landing Calendar

Лендинг с интеграцией календаря Exchange через EWS.

## Запуск

```bash
npm install
npm start
```

Откройте `http://localhost:3000` и заполните:
- `hostname` (например `mail.company.local` или полный URL),
- `EWS path` (по умолчанию `/EWS/Exchange.asmx`),
- `Тип авторизации`.

### OAuth2 (основной режим)

Можно использовать один из двух вариантов:

1. **Готовый access token**  
   Заполните поле `Готовый access token`.

2. **Получение токена в приложении**  
   Заполните:
   - `OAuth2 token endpoint`
   - `OAuth2 client id`
   - `OAuth2 client secret`
   - `OAuth2 scope` (по умолчанию `https://outlook.office365.com/.default`)
   - `grant_type` (по умолчанию `client_credentials`)

### Basic Auth (резервный режим)

Если выберете Basic Auth, нужно заполнить:
- `login`
- `password`

## Что реализовано

- Простая landing-страница с формой подключения.
- Backend endpoint `POST /api/calendar/events`, который ходит в EWS SOAP.
- Загрузка событий из папки Calendar и отображение в месячной сетке.

## Важно

- Для OAuth2 в Exchange/Entra приложение должно иметь права для EWS.
- Токен и секреты отправляются только на ваш backend (`/api/calendar/events`) и не сохраняются в файлы проекта.