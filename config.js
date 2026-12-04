/* Адрес сервера (веб-приложение Apps Script таблицы). Ключей здесь нет и быть не должно.
   ДУБЛЬ: подставляется адрес развертывания таблицы «ДУБЛЬ — Рапорты прорабов». */
window.KRM_API = "https://script.google.com/macros/s/AKfycbzp3CiLv27YtHHJKa5zLtnxSD6ovLT21ZTUnr4t3vd5TM6wXzNOE5etqqo7JMLhyZeZ/exec";
/* Адрес «Заявок на вывоз». В дубле пусто: вкладка вывоза скрыта, боевые «Заявки» не затрагиваются. */
window.KRM_ZV_URL = "";
/* Защита (v2.4): страницы разрешают запросы только к script.google.com / script.googleusercontent.com.
   Если адрес «Заявок» (window.KRM_ZV_URL) будет на другом сервере — его нужно добавить в connect-src
   в строке Content-Security-Policy каждой страницы, иначе вкладка «Вывоз» не загрузится. */
