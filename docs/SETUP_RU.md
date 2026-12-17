# Быстрый запуск и обновление автоматизации (Google Sheets + iPhone)

Всё уже подготовлено под парный абонемент (**Her Body Massage + His Body Massage + Facial Massage**, срок 6 месяцев, SMS на английском только клиентке, напоминания за 2 месяца и за 1 месяц).

Поддерживаются любые комбинации услуг за один визит в **одном общем SMS**:
- любая одна услуга (`Her Body Massage`, `His Body Massage` или `Facial Massage`)
- быстрые комбо в один тап: `Her + His`, `Her + Facial`, `His + Facial`, `All 3`
- или ручной выбор галочками прямо на карточках услуг

Кнопка **Undo** автоматически умеет отменять сразу весь последний визит целиком (даже если в нём было 2 или 3 услуги вместе) и готовит одно общее SMS с исправлением.

## Как обновить уже работающую таблицу (30 секунд, без переустановки иконки на iPhone)

Если таблица и иконка на iPhone уже работают:
1. Откройте вашу Google Таблицу -> **Extensions -> Apps Script**.
2. Удалите старый текст в `Code.gs`, вставьте целиком обновлённый [src/Code.gs](../src/Code.gs) и нажмите **Save** (иконка дискеты).
3. Справа вверху нажмите **Deploy -> Manage deployments** (не New deployment!).
4. Нажмите значок **карандаша (Edit)** у активного деплоя -> в поле **Version** выберите **New version** -> нажмите **Deploy**.

Ссылка `/exec` останется прежней, и иконка «Massage Log» на iPhone обновится сама при следующем открытии.

## Запуск с нуля (5 минут)

### 1. Вставить скрипт в новую Google Таблицу
1. Откройте [sheets.new](https://sheets.new) под Google-аккаунтом жены (или вашим).
2. В верхнем меню откройте **Extensions -> Apps Script**.
3. Удалите всё в файле `Code.gs`, скопируйте туда целиком код из [src/Code.gs](../src/Code.gs) и нажмите **Save**.

### 2. Развернуть вкладки в один клик
1. Вернитесь в Google Таблицу и обновите страницу (`F5`).
2. В верхнем меню нажмите **Massage Tracker -> 1. Setup / Repair Sheet**.
3. Дайте разрешение скрипту (**Continue -> ваш аккаунт -> Advanced -> Go to ... (unsafe) -> Allow**).
4. Скрипт сам создаст три вкладки (`Settings`, `Packages`, `Visit Log`), формулы и стартовую строку.

### 3. Вписать номер телефона и имя мастера
1. На вкладке **Packages** в строке `PKG-001` проверьте имя, телефон (`C2`), дату старта (`D2`) и лимиты услуг.
2. На вкладке **Settings**:
   - В `B3` (`Therapist / Studio Name`) впишите имя мастера для подписи в конце SMS.
   - В `B8` (`Email Copy For Reminders`) впишите email для уведомлений о напоминаниях.

### 4. Опубликовать Web App и добавить иконку на iPhone
1. Снова откройте **Extensions -> Apps Script** -> справа вверху **Deploy -> New deployment**.
2. Тип: **Web app**, `Execute as`: **Me**, `Who has access`: **Anyone** -> нажмите **Deploy**.
3. Скопируйте полученную ссылку (`/exec`) и вставьте её в **Settings -> B10** (`Web App URL`).
4. В ячейке **B11** (`iPhone Panel Link`) появится готовая ссылка. Откройте её в **Safari** на iPhone -> **Share -> Add to Home Screen**.

## Автоматические напоминания за 2 месяца и за 1 месяц

- **Вариант А (1 клик, без Shortcuts):** В меню Google Таблицы нажмите **Massage Tracker -> 4. Enable Daily Email Reminder Check**. В нужный день придёт письмо, а сверху в пульте на iPhone загорится жёлтая кнопка **Reminder Due**.
- **Вариант Б (полный автомат SMS на iPhone):** В **Shortcuts -> Automation -> + -> Time of Day** (10:00 AM, Daily, Run Immediately) добавьте запрос POST JSON на URL из `Settings!B10` с полями `token` и `action: reminders`, проверку `count > 0` и цикл `Repeat with Each` по `reminders` с блоком `Send Message` (`Show When Run: OFF`).
