# Macros-LLM
# CVSS4macro — генерация вектора CVSS v4.0 из выделенного текста (Word VBA)

Автоматизирует разбор описаний уязвимостей прямо в Microsoft Word: вы выделяете фрагмент (описание бага/сценарий атаки), макрос отправляет его в LLM и добавляет к выделению комментарий с **вектором CVSS 4.0** и краткими пояснениями к метрикам.


## Возможности

- Определяет **только Base-метрики** CVSS v4.0 и формирует строку вектора.
- Возвращает результат строго в формате:  
  `VECTOR=CVSS:4.0/AV:../AC:../AT:../PR:../UI:../VC:../VI:../VA:../SC:../SI:../SA:..; EXPLAIN=...`
- Записывает вектор и пояснения в **комментарий к выделенному фрагменту**.
- Работает с **OpenAI-совместимыми** Chat Completions API:
  - OpenAI, Mistral, Groq (OpenAI-compatible), OpenRouter.
  - Локальные серверы: vLLM, Ollama (`/v1/chat/completions`), LM Studio, LocalAI и т.п.
- Windows: через `WinHttp.WinHttpRequest`.  
  macOS: через `AppleScriptTask` + `curl`.

> **Важно:** макрос **не** считает числовой балл и **не** использует Threat/Environmental группы.


## Как это работает

1. Забирает выделенный в Word текст.
2. Формирует промпт с краткими правилами CVSS v4.0 (Base-группа).
3. Отправляет запрос в `LLM_ENDPOINT` с `model=LLM_MODEL` (temperature=0).
4. Извлекает `choices[0].message.content` (или fallback на сырой текст).
5. Парсит `VECTOR=...; EXPLAIN=...` и добавляет комментарий к выделению.


## Требования

- **Microsoft Word** для Windows или macOS (рекомендуется Microsoft 365 / Office 2019+).
- Доступ к **LLM** с **OpenAI-совместимым** Chat Completions API.
- API-ключ провайдера (если требуется).
- Для macOS: разрешён запуск AppleScript и наличие `LLMHelper.scpt` (см. ниже).


## Установка

### 1) Импорт модуля VBA
1. Откройте Word → **Alt+F11** (VBA Editor).
2. `File → Import File...` и выберите файл модуля `CVSS4macro.bas`  
   *(или вставьте содержимое в модуль `Normal.dotm` / вашу .dotm-надстройку)*.
3. Сохраните.

### 2) Разрешите макросы
Word → **File → Options → Trust Center → Trust Center Settings → Macro Settings** → включите подходящий уровень доверия (по политике вашей организации).

### 3) macOS: добавьте AppleScript (только для Mac)
1. Создайте файл `LLMHelper.scpt` со скриптом ниже.
2. Поместите его в:  
   `~/Library/Application Scripts/com.microsoft.Word/LLMHelper.scpt`
3. Убедитесь, что Word имеет доступ к выполнению AppleScript.
