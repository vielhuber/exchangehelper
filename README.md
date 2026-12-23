[![build status](https://github.com/vielhuber/exchangehelper/actions/workflows/ci.yml/badge.svg)](https://github.com/vielhuber/exchangehelper/actions)
[![GitHub Tag](https://img.shields.io/github/v/tag/vielhuber/exchangehelper)](https://github.com/vielhuber/exchangehelper/tags)
[![Code Style](https://img.shields.io/badge/code_style-psr--12-ff69b4.svg)](https://www.php-fig.org/psr/psr-12/)
[![License](https://img.shields.io/github/license/vielhuber/exchangehelper)](https://github.com/vielhuber/exchangehelper/blob/main/LICENSE.md)
[![Last Commit](https://img.shields.io/github/last-commit/vielhuber/exchangehelper)](https://github.com/vielhuber/exchangehelper/commits)
[![PHP Version Support](https://img.shields.io/packagist/php-v/vielhuber/exchangehelper)](https://packagist.org/packages/vielhuber/exchangehelper)
[![Packagist Downloads](https://img.shields.io/packagist/dt/vielhuber/exchangehelper)](https://packagist.org/packages/vielhuber/exchangehelper)

# 📇 exchangehelper 📇

exchangehelper is a helper for Exchange, Outlook and Microsoft 365.

it focuses on contacts, trusted senders, calendar events and Microsoft To Do lists/tasks. mail stays outside this package because it is already covered by mailhelper.

## installation

install once with [composer](https://getcomposer.org/):

```
composer require vielhuber/exchangehelper
```

then add this to your files:

```php
require __DIR__ . '/vendor/autoload.php';
use vielhuber\exchangehelper\exchangehelper;
```

## setup

exchangehelper always reads Microsoft credentials from the `.env` in your project root. do not pass secrets in php.

create or extend your existing project `.env`:

```dotenv
EXCHANGEHELPER_GRAPH_TENANT_ID=example.onmicrosoft.com
EXCHANGEHELPER_GRAPH_CLIENT_ID=00000000-0000-0000-0000-000000000000
EXCHANGEHELPER_GRAPH_CLIENT_SECRET=secret
EXCHANGEHELPER_GRAPH_USER_ID=user@example.com
```

exchangehelper uses Microsoft Graph application permissions. this is the server-to-server flow:

1. open [entra app registrations](https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) and create a new app registration.
2. copy **application (client) id** to `EXCHANGEHELPER_GRAPH_CLIENT_ID` and **directory (tenant) id** to `EXCHANGEHELPER_GRAPH_TENANT_ID`.
3. create a client secret under **certificates & secrets** and copy its value to `EXCHANGEHELPER_GRAPH_CLIENT_SECRET`.
4. open **api permissions**, click **add a permission**, choose **Microsoft Graph**, then choose **application permissions**.
5. search and add these permissions:
    - `Contacts.ReadWrite`
    - `Calendars.ReadWrite`
    - `Tasks.Read.All`
    - `Tasks.ReadWrite.All`
6. click **grant admin consent** for the tenant and confirm the prompt. the status column should show a green checkmark for every permission.
7. set `EXCHANGEHELPER_GRAPH_USER_ID` to the mailbox user, for example `user@example.com`.

only for [trusted senders](#trusted-senders), reuse the existing app and client secret and complete two extra steps:

1. in the app registration, go to **API permissions → Add a permission → APIs my organization uses → Office 365 Exchange Online → Application permissions**. select `Exchange.ManageAsApp`, click **Add permissions** and grant admin consent for the tenant.
2. in [Entra ID → Roles and administrators](https://portal.azure.com/#view/Microsoft_AAD_IAM/AllRolesBlade), open **Exchange Recipient Administrator → Add assignments**. select the enterprise application matching `EXCHANGEHELPER_GRAPH_CLIENT_ID`, not your user account, and click **Add**.

this role can modify recipients across the tenant. for narrower access, use a [custom Exchange role group](https://learn.microsoft.com/en-us/powershell/exchange/app-only-auth-powershell-v2?view=exchange-ps#step-5-assign-role-permissions-to-the-application) instead, with `Get-MailboxJunkEmailConfiguration` for reading and `Set-MailboxJunkEmailConfiguration` for changes.

```dotenv
EXCHANGEHELPER_GRAPH_TENANT_ID=example.onmicrosoft.com
EXCHANGEHELPER_GRAPH_CLIENT_ID=00000000-0000-0000-0000-000000000000
EXCHANGEHELPER_GRAPH_CLIENT_SECRET=secret
EXCHANGEHELPER_GRAPH_USER_ID=user@example.com
```

```php
$exchange = new exchangehelper();
```

## usage

### contacts

```php
$created = $exchange->addContact([
    'display_name' => 'Alex Example', 'title' => 'Dr.', 'first_name' => 'Alex',
    'middle_name' => 'Lee', 'last_name' => 'Example', 'suffix' => 'Jr.', 'nickname' => 'Lex',
    'yomi_given_name' => 'アレックス', 'yomi_surname' => 'エグザンプル', 'yomi_company_name' => 'サンプル',
    'emails' => ['alex@example.org', 'work@example.org', 'other@example.org'],
    'phones' => [
        'home' => ['555-0100', '555-0101'], 'business' => ['555-0102', '555-0103'],
        'mobile' => '555-0104', 'car' => '555-0105', 'other' => '555-0106', 'primary' => '555-0107',
        'pager' => '555-0108', 'business_fax' => '555-0109', 'home_fax' => '555-0110',
        'other_fax' => '555-0111', 'company_main' => '555-0112', 'callback' => '555-0113',
        'radio' => '555-0114', 'telex' => '555-0115', 'tty_tdd' => '555-0116',
        'assistant' => '555-0117', 'isdn' => '555-0118'
    ],
    'im_address' => 'chat@example.org', 'job_title' => 'Designer', 'department' => 'Studio',
    'company_name' => 'Sample Ltd.', 'office_location' => 'Room 4', 'manager' => 'Robin Sample',
    'assistant_name' => 'Sam Sample',
    'addresses' => [
        'business' => ['street' => '1 Lane', 'city' => 'Boston', 'state' => 'MA', 'postal_code' => '02108', 'country' => 'US'],
        'private' => ['street' => '2 Lane', 'city' => 'Salem', 'state' => 'MA', 'postal_code' => '01970', 'country' => 'US'],
        'other' => ['street' => '3 Lane', 'city' => 'Lynn', 'state' => 'MA', 'postal_code' => '01901', 'country' => 'US']
    ],
    'personal_url' => 'https://example.org/alex', 'url' => 'https://example.org',
    'spouse_name' => 'Kim Example', 'hobby' => 'Chess', 'location' => 'Boston',
    'birthday' => '1990-04-15', 'anniversary' => '2020-06-10', 'notes' => 'Met at a workshop.',
    'categories' => ['studio']
]);

$contacts = $exchange->getContacts(query: 'Example', limit: 10);
$contact = $exchange->getContact(id: $created['id']);
$updated = $exchange->updateContact(id: $created['id'], data: [
    'addresses' => ['business' => ['city' => 'Cambridge']], 'mobile_phone' => null
]);

$exchange->removeContact(id: $created['id']);
```

omit fields you don't want to change. use `''`, `null` or `false` to clear a field, address or group. `'0'` is a valid value. `[]` clears the specified list (`phones`, `emails` or `categories`).

- use `phones` to replace **all** numbers, including faxes. `private` is an alias for `home`.
- to change individual numbers, omit `phones` and use the CSV column names in snake case, e.g. `home_phone_2`, `mobile_phone`, `car_phone`, `tty_tdd_phone` or `business_fax`.
- positions start at zero. use `'emails' => [2 => 'third@example.org']` for the third email address or `email` for the first, not both. omitted email positions and street address fields stay unchanged.
- the Outlook CSV column `Schools` has no documented writable Graph contact or MAPI property. it isn't stored in notes.

### trusted senders

exchangehelper calls Exchange Online's internal `InvokeCommand` endpoint via PHP and cURL with a separate access token. no PowerShell installation or client certificate is required. this endpoint can change without notice.

add or remove one external email address or domain at a time. other entries in the configured mailbox stay unchanged.

```php
$senders = $exchange->getTrustedSenders();
$exchange->addTrustedSender('sender@example.org');
$exchange->removeTrustedSender('sender@example.org');
```

### calendar

```php
$events = $exchange->getCalendarEvents(
    start: '2026-05-01T00:00:00Z',
    end: '2026-05-31T23:59:59Z',
    limit: 50
);

$event = $exchange->addCalendarEvent([
    'subject' => 'Project sync',
    'start' => '2026-05-21T10:00:00',
    'end' => '2026-05-21T10:30:00',
    'timezone' => 'Europe/Berlin',
    'location' => 'Teams',
    'attendees' => ['ada@example.com']
]);

$exchange->removeCalendarEvent(id: $event['id']);
```

### to do

```php
$lists = $exchange->getTodoLists();
$tasks = $exchange->getTodoTasks(list_id: $lists[0]['id']);

$task = $exchange->addTodoTask(list_id: $lists[0]['id'], data: [
    'title' => 'Prepare meeting',
    'body' => 'Collect notes',
    'due' => '2026-05-21T18:00:00',
    'timezone' => 'Europe/Berlin'
]);

$exchange->updateTodoTask(list_id: $lists[0]['id'], id: $task['id'], data: [
    'status' => 'completed'
]);
```

## mcp server

exchangehelper ships as a standalone [mcp](https://modelcontextprotocol.io/) server for ai-agent workflows.

```
# run this from your project root where .env lives
vendor/bin/mcp-server.php
```

the server speaks both stdio (CLI invocation) and HTTP via [simplemcp](https://github.com/vielhuber/simplemcp). `auth: 'static'` mode expects the bearer token in `MCP_TOKEN` from your project `.env`.

available tools:

- `contacts_search(query?, limit?)`
- `contacts_get(id)`
- `contacts_create(...)` and `contacts_update(id, ...)` accept the contact fields above.
- `contacts_delete(id)`
- `trusted_senders_list()`, `trusted_senders_add(sender)`, `trusted_senders_remove(sender)`
- `calendar_list_events(start?, end?, limit?)`
- `todo_list_lists()`
- `todo_list_tasks(list_id?)`
- `todo_create_task(list_id, title, body?, due?)`

## tests

the test suite reads the project `.env`. if Microsoft Graph credentials are present, it runs one live test against that server; otherwise the live test is skipped. the live test only creates/update/deletes its own `exchangehelper integration ...` test entries:

```bash
vendor/bin/phpunit
```
