<?php
declare(strict_types=1);

namespace vielhuber\exchangehelper;

use RuntimeException;
use stdClass;
use vielhuber\simplemcp\Attributes\McpTool;
use vielhuber\simplemcp\Attributes\Schema;

final class exchangehelper
{
    private const DEFAULT_GRAPH_BASE_URL = 'https://graph.microsoft.com/v1.0';
    private const EXCHANGE_BASE_URL = 'https://outlook.office365.com';

    private const CONTACT_FIELDS = [
        'display_name' => 'displayName',
        'first_name' => 'givenName',
        'middle_name' => 'middleName',
        'last_name' => 'surname',
        'title' => 'title',
        'suffix' => 'generation',
        'nickname' => 'nickName',
        'yomi_given_name' => 'yomiGivenName',
        'yomi_surname' => 'yomiSurname',
        'yomi_company_name' => 'yomiCompanyName',
        'company_name' => 'companyName',
        'job_title' => 'jobTitle',
        'department' => 'department',
        'office_location' => 'officeLocation',
        'manager' => 'manager',
        'assistant_name' => 'assistantName',
        'url' => 'businessHomePage',
        'spouse_name' => 'spouseName',
        'notes' => 'personalNotes'
    ];
    private const EMAIL_FIELDS = ['primaryEmailAddress', 'secondaryEmailAddress', 'tertiaryEmailAddress'];
    private const ADDRESSES = ['private' => 'homeAddress', 'business' => 'businessAddress', 'other' => 'otherAddress'];
    private const ADDRESS_FIELDS = [
        'street' => 'street',
        'postal_code' => 'postalCode',
        'city' => 'city',
        'state' => 'state',
        'country' => 'countryOrRegion'
    ];
    private const CONTACT_PROPERTIES = [
        'personal_url' => 'String 0x3A50',
        'hobby' => 'String 0x3A43',
        'location' => 'String 0x3A0D'
    ];
    private const ANNIVERSARY = 'SystemTime 0x3A41';
    private const ANNIVERSARY_LOCAL = 'SystemTime {00062004-0000-0000-C000-000000000046} Id 0x80DF';
    private const PHONE_PAIRS = [
        'home' => ['home_phone' => 'String 0x3A09', 'home_phone_2' => 'String 0x3A2F'],
        'business' => ['business_phone' => 'String 0x3A08', 'business_phone_2' => 'String 0x3A1B']
    ];
    private const PHONE_PROPERTIES = [
        'car' => ['car_phone', 'String 0x3A1E'],
        'other' => ['other_phone', 'String 0x3A1F'],
        'primary' => ['primary_phone', 'String 0x3A1A'],
        'pager' => ['pager', 'String 0x3A21'],
        'business_fax' => ['business_fax', 'String 0x3A24'],
        'home_fax' => ['home_fax', 'String 0x3A25'],
        'other_fax' => ['other_fax', 'String 0x3A23'],
        'company_main' => ['company_main_phone', 'String 0x3A57'],
        'callback' => ['callback', 'String 0x3A02'],
        'radio' => ['radio_phone', 'String 0x3A1D'],
        'telex' => ['telex', 'String 0x3A2C'],
        'tty_tdd' => ['tty_tdd_phone', 'String 0x3A4B'],
        'assistant' => ['assistant_phone', 'String 0x3A2E'],
        'isdn' => ['isdn', 'String 0x3A2D']
    ];

    private const CLEAR_VALUES = ['', null, false];
    private const TEXT = ['type' => ['string', 'null', 'boolean'], 'not' => ['enum' => [true]]];
    private const PHONE = ['anyOf' => [self::TEXT, ['type' => 'array', 'maxItems' => 1, 'items' => self::TEXT]]];
    private const PAIR = [
        'anyOf' => [
            self::TEXT,
            ['type' => 'array', 'maxItems' => 2, 'items' => self::TEXT],
            [
                'type' => 'object',
                'minProperties' => 1,
                'patternProperties' => ['^[01]$' => self::TEXT],
                'additionalProperties' => false
            ]
        ]
    ];
    private const ADDRESS = [
        'anyOf' => [
            ['enum' => self::CLEAR_VALUES],
            [
                'type' => 'object',
                'properties' => [
                    'street' => self::TEXT,
                    'postal_code' => self::TEXT,
                    'city' => self::TEXT,
                    'state' => self::TEXT,
                    'country' => self::TEXT
                ],
                'additionalProperties' => false
            ]
        ]
    ];
    private const CONTACT_INPUT = [
        'display_name' => self::TEXT,
        'email' => self::TEXT,
        'mobile_phone' => self::TEXT,
        'company_name' => self::TEXT,
        'job_title' => self::TEXT,
        'first_name' => self::TEXT,
        'middle_name' => self::TEXT,
        'last_name' => self::TEXT,
        'title' => self::TEXT,
        'suffix' => self::TEXT,
        'nickname' => self::TEXT,
        'yomi_given_name' => self::TEXT,
        'yomi_surname' => self::TEXT,
        'yomi_company_name' => self::TEXT,
        'department' => self::TEXT,
        'office_location' => self::TEXT,
        'manager' => self::TEXT,
        'assistant_name' => self::TEXT,
        'im_address' => self::TEXT,
        'url' => self::TEXT,
        'personal_url' => self::TEXT,
        'spouse_name' => self::TEXT,
        'hobby' => self::TEXT,
        'location' => self::TEXT,
        'birthday' => self::TEXT,
        'anniversary' => self::TEXT,
        'notes' => self::TEXT,
        'home_phone' => self::TEXT,
        'home_phone_2' => self::TEXT,
        'business_phone' => self::TEXT,
        'business_phone_2' => self::TEXT,
        'car_phone' => self::TEXT,
        'other_phone' => self::TEXT,
        'primary_phone' => self::TEXT,
        'pager' => self::TEXT,
        'business_fax' => self::TEXT,
        'home_fax' => self::TEXT,
        'other_fax' => self::TEXT,
        'company_main_phone' => self::TEXT,
        'callback' => self::TEXT,
        'radio_phone' => self::TEXT,
        'telex' => self::TEXT,
        'tty_tdd_phone' => self::TEXT,
        'assistant_phone' => self::TEXT,
        'isdn' => self::TEXT,
        'emails' => [
            'description' => 'Positions 0–2. Use null to clear a position or [] to clear all.',
            'anyOf' => [
                self::TEXT,
                ['type' => 'array', 'maxItems' => 3, 'items' => self::TEXT],
                [
                    'type' => 'object',
                    'minProperties' => 1,
                    'patternProperties' => ['^[012]$' => self::TEXT],
                    'additionalProperties' => false
                ]
            ]
        ],
        'phones' => [
            'description' => 'Replaces ALL numbers and faxes. For single changes use e.g. mobile_phone or home_fax.',
            'anyOf' => [
                ['enum' => self::CLEAR_VALUES],
                ['type' => 'array', 'maxItems' => 0],
                [
                    'type' => 'object',
                    'minProperties' => 1,
                    'not' => ['required' => ['private', 'home']],
                    'properties' => [
                        'home' => self::PAIR,
                        'private' => self::PAIR,
                        'business' => self::PAIR,
                        'mobile' => self::PHONE,
                        'car' => self::PHONE,
                        'other' => self::PHONE,
                        'primary' => self::PHONE,
                        'pager' => self::PHONE,
                        'business_fax' => self::PHONE,
                        'home_fax' => self::PHONE,
                        'other_fax' => self::PHONE,
                        'company_main' => self::PHONE,
                        'callback' => self::PHONE,
                        'radio' => self::PHONE,
                        'telex' => self::PHONE,
                        'tty_tdd' => self::PHONE,
                        'assistant' => self::PHONE,
                        'isdn' => self::PHONE
                    ],
                    'additionalProperties' => false
                ]
            ]
        ],
        'addresses' => [
            'anyOf' => [
                ['enum' => self::CLEAR_VALUES],
                [
                    'type' => 'object',
                    'properties' => ['private' => self::ADDRESS, 'business' => self::ADDRESS, 'other' => self::ADDRESS],
                    'additionalProperties' => false
                ]
            ]
        ],
        'categories' => ['anyOf' => [self::TEXT, ['type' => 'array', 'items' => self::TEXT]]]
    ];
    private const CONTACT_SCHEMA = [
        'type' => 'object',
        'minProperties' => 1,
        'properties' => self::CONTACT_INPUT,
        'additionalProperties' => false,
        'not' => [
            'anyOf' => [
                ['required' => ['email', 'emails']],
                ['required' => ['phones', 'mobile_phone']],
                ['required' => ['phones', 'home_phone']],
                ['required' => ['phones', 'home_phone_2']],
                ['required' => ['phones', 'business_phone']],
                ['required' => ['phones', 'business_phone_2']],
                ['required' => ['phones', 'car_phone']],
                ['required' => ['phones', 'other_phone']],
                ['required' => ['phones', 'primary_phone']],
                ['required' => ['phones', 'pager']],
                ['required' => ['phones', 'business_fax']],
                ['required' => ['phones', 'home_fax']],
                ['required' => ['phones', 'other_fax']],
                ['required' => ['phones', 'company_main_phone']],
                ['required' => ['phones', 'callback']],
                ['required' => ['phones', 'radio_phone']],
                ['required' => ['phones', 'telex']],
                ['required' => ['phones', 'tty_tdd_phone']],
                ['required' => ['phones', 'assistant_phone']],
                ['required' => ['phones', 'isdn']]
            ]
        ]
    ];

    private array $config;
    private array $accessTokens = [];

    public function __construct()
    {
        $this->loadEnvFile();
        $this->config = $this->envConfig();
    }

    public static function create(): self
    {
        return new self();
    }

    public function getContacts(?string $query = null, int $limit = 50): array
    {
        $limit = $this->normalizeLimit($limit);
        $contacts = $this->graphCollection($this->userPath('/contacts'), self::contactQuery($limit));
        $contacts = array_map(self::normalizeGraphContact(...), $contacts);
        return array_slice($this->filterContacts($contacts, $query), offset: 0, length: $limit);
    }

    public function getContact(string $id): array
    {
        $path = $this->userPath('/contacts/' . rawurlencode($id));
        return self::normalizeGraphContact($this->graphRequest('GET', $path, query: self::contactQuery()));
    }

    public function addContact(array $data): array
    {
        $contact = $this->buildGraphContact($data);
        $created = $this->graphRequest('POST', $this->userPath('/contacts'), $contact);
        return $this->getContact($created['id']);
    }

    public function updateContact(string $id, array $data): array
    {
        $contact = $this->buildGraphContact($data, update: true);
        $path = $this->userPath('/contacts/' . rawurlencode($id));
        $current = $this->getContact($id);
        $raw = $current['raw'];
        // Graph replaces structured values, including the display name attached to each email address.
        foreach (self::ADDRESSES as $field) {
            if (isset($contact[$field])) {
                $contact[$field] += ($raw[$field] ?? []) + array_fill_keys(self::ADDRESS_FIELDS, value: null);
            }
        }
        foreach (self::EMAIL_FIELDS as $index => $field) {
            if (!isset($contact[$field])) {
                continue;
            }
            $address = $current['emails'][$index] ?? '';
            if ($contact[$field]['address'] === $address) {
                unset($contact[$field]);
                continue;
            }
            $name = $raw[$field]['name'] ?? '';
            if ($name !== '' && $name !== $address) {
                $contact[$field]['name'] = $name;
            }
        }
        if (isset($contact['imAddresses'][0])) {
            $contact['imAddresses'] += $raw['imAddresses'] ?? [];
        }
        if (array_key_exists('anniversary', $data)) {
            $stored = self::contactProperties($raw);
            $properties = $contact['singleValueExtendedProperties'];
            unset($contact['singleValueExtendedProperties']);
            foreach ($properties as $property) {
                if ($property['value'] !== null || isset($stored[strtolower($property['id'])])) {
                    $contact['singleValueExtendedProperties'][] = $property;
                }
            }
        }
        if ($contact === []) {
            return $current;
        }
        // Graph can recalculate an omitted display name.
        if (!array_key_exists('displayName', $contact) && isset($raw['displayName'])) {
            $contact['displayName'] = $raw['displayName'];
        }
        $this->graphRequest('PATCH', $path, $contact);
        $saved = $this->getContact($id);
        if (array_key_exists('phones', $data) && $saved['phones'] !== self::normalizeGraphContact($contact)['phones']) {
            throw new RuntimeException('exchangehelper: Graph returned different phone numbers after the update.');
        }
        $properties = self::contactProperties($saved['raw']);
        foreach ($contact['singleValueExtendedProperties'] ?? [] as $property) {
            $stored = $properties[strtolower($property['id'])] ?? '';
            if ((string) $property['value'] === '' && $stored !== '') {
                throw new RuntimeException('exchangehelper: Graph did not clear ' . $property['id'] . '.');
            }
        }
        return $saved;
    }

    public function removeContact(string $id): void
    {
        $this->graphRequest('DELETE', $this->userPath('/contacts/' . rawurlencode($id)));
    }

    public function getTrustedSenders(): array
    {
        $response = $this->exchangeRequest('Get-MailboxJunkEmailConfiguration');
        $mailboxes = $response['value'] ?? null;
        $senders = $mailboxes[0]['TrustedSendersAndDomains'] ?? null;
        if (
            !is_array($mailboxes) ||
            count($mailboxes) !== 1 ||
            isset($response['@odata.nextLink']) ||
            !is_array($senders) ||
            !array_is_list($senders) ||
            array_filter($senders, is_string(...)) !== $senders
        ) {
            throw new RuntimeException('exchangehelper: expected one mailbox with a safe senders list.');
        }
        return $senders;
    }

    public function addTrustedSender(string $sender): void
    {
        $this->updateTrustedSender($sender, add: true);
    }

    public function removeTrustedSender(string $sender): void
    {
        $this->updateTrustedSender($sender, add: false);
    }

    public function getCalendarEvents(?string $start = null, ?string $end = null, int $limit = 50): array
    {
        $limit = $this->normalizeLimit($limit);
        $path = $this->userPath('/calendar/events');
        $query = [
            '$top' => min(999, $limit),
            '$orderby' => 'start/dateTime'
        ];

        if ($start !== null && $end !== null) {
            $path = $this->userPath('/calendarView');
            $query['startDateTime'] = $start;
            $query['endDateTime'] = $end;
        }

        $events = $this->graphCollection($path, $query);
        $events = array_map(fn(array $event): array => self::normalizeGraphEvent($event), $events);
        return array_slice($events, 0, $limit);
    }

    public function addCalendarEvent(array $data): array
    {
        return self::normalizeGraphEvent($this->graphRequest('POST', $this->userPath('/calendar/events'), $this->buildGraphEvent($data)));
    }

    public function updateCalendarEvent(string $id, array $data): array
    {
        return self::normalizeGraphEvent($this->graphRequest('PATCH', $this->userPath('/events/' . rawurlencode($id)), $this->buildGraphEvent($data)));
    }

    public function removeCalendarEvent(string $id): void
    {
        $this->graphRequest('DELETE', $this->userPath('/events/' . rawurlencode($id)));
    }

    public function getTodoLists(): array
    {
        return array_map(
            fn(array $list): array => self::normalizeGraphTodoList($list),
            $this->graphCollection($this->userPath('/todo/lists'))
        );
    }

    public function getTodoTasks(?string $list_id = null): array
    {
        if ($list_id !== null && $list_id !== '') {
            return array_map(
                fn(array $task): array => self::normalizeGraphTodoTask($task, $list_id),
                $this->graphCollection($this->userPath('/todo/lists/' . rawurlencode($list_id) . '/tasks'))
            );
        }

        $tasks = [];
        foreach ($this->getTodoLists() as $list) {
            foreach ($this->getTodoTasks((string) $list['id']) as $task) {
                $tasks[] = $task;
            }
        }
        return $tasks;
    }

    public function addTodoTask(string $list_id, array $data): array
    {
        return self::normalizeGraphTodoTask(
            $this->graphRequest('POST', $this->userPath('/todo/lists/' . rawurlencode($list_id) . '/tasks'), $this->buildGraphTodoTask($data)),
            $list_id
        );
    }

    public function updateTodoTask(string $list_id, string $id, array $data): array
    {
        return self::normalizeGraphTodoTask(
            $this->graphRequest('PATCH', $this->userPath('/todo/lists/' . rawurlencode($list_id) . '/tasks/' . rawurlencode($id)), $this->buildGraphTodoTask($data)),
            $list_id
        );
    }

    public function removeTodoTask(string $list_id, string $id): void
    {
        $this->graphRequest('DELETE', $this->userPath('/todo/lists/' . rawurlencode($list_id) . '/tasks/' . rawurlencode($id)));
    }

    #[McpTool(name: 'contacts_search')]
    public function contactsSearch(?string $query = null, ?int $limit = null): array
    {
        return ['items' => $this->getContacts(query: $query, limit: $limit ?? 10)];
    }

    #[McpTool(name: 'contacts_get')]
    public function contactsGet(string $id): array
    {
        return $this->getContact(id: $id);
    }

    #[McpTool(name: 'contacts_create', description: 'Create a contact. Use YYYY-MM-DD for birthday and anniversary.')]
    #[Schema(definition: self::CONTACT_SCHEMA)]
    public function contactsCreate(
        string|bool|stdClass|null $display_name = new stdClass(),
        string|bool|stdClass|null $email = new stdClass(),
        string|bool|stdClass|null $mobile_phone = new stdClass(),
        string|bool|stdClass|null $company_name = new stdClass(),
        string|bool|stdClass|null $job_title = new stdClass(),
        string|bool|stdClass|null $first_name = new stdClass(),
        string|bool|stdClass|null $middle_name = new stdClass(),
        string|bool|stdClass|null $last_name = new stdClass(),
        string|bool|stdClass|null $title = new stdClass(),
        string|bool|stdClass|null $suffix = new stdClass(),
        string|bool|stdClass|null $nickname = new stdClass(),
        string|bool|stdClass|null $yomi_given_name = new stdClass(),
        string|bool|stdClass|null $yomi_surname = new stdClass(),
        string|bool|stdClass|null $yomi_company_name = new stdClass(),
        string|bool|stdClass|null $department = new stdClass(),
        string|bool|stdClass|null $office_location = new stdClass(),
        string|bool|stdClass|null $manager = new stdClass(),
        string|bool|stdClass|null $assistant_name = new stdClass(),
        string|bool|stdClass|null $im_address = new stdClass(),
        string|bool|stdClass|null $url = new stdClass(),
        string|bool|stdClass|null $personal_url = new stdClass(),
        string|bool|stdClass|null $spouse_name = new stdClass(),
        string|bool|stdClass|null $hobby = new stdClass(),
        string|bool|stdClass|null $location = new stdClass(),
        string|bool|stdClass|null $birthday = new stdClass(),
        string|bool|stdClass|null $anniversary = new stdClass(),
        string|bool|stdClass|null $notes = new stdClass(),
        array|string|bool|stdClass|null $emails = new stdClass(),
        array|string|bool|stdClass|null $phones = new stdClass(),
        array|string|bool|stdClass|null $addresses = new stdClass(),
        array|string|bool|stdClass|null $categories = new stdClass(),
        string|bool|stdClass|null $home_phone = new stdClass(),
        string|bool|stdClass|null $home_phone_2 = new stdClass(),
        string|bool|stdClass|null $business_phone = new stdClass(),
        string|bool|stdClass|null $business_phone_2 = new stdClass(),
        string|bool|stdClass|null $car_phone = new stdClass(),
        string|bool|stdClass|null $other_phone = new stdClass(),
        string|bool|stdClass|null $primary_phone = new stdClass(),
        string|bool|stdClass|null $pager = new stdClass(),
        string|bool|stdClass|null $business_fax = new stdClass(),
        string|bool|stdClass|null $home_fax = new stdClass(),
        string|bool|stdClass|null $other_fax = new stdClass(),
        string|bool|stdClass|null $company_main_phone = new stdClass(),
        string|bool|stdClass|null $callback = new stdClass(),
        string|bool|stdClass|null $radio_phone = new stdClass(),
        string|bool|stdClass|null $telex = new stdClass(),
        string|bool|stdClass|null $tty_tdd_phone = new stdClass(),
        string|bool|stdClass|null $assistant_phone = new stdClass(),
        string|bool|stdClass|null $isdn = new stdClass()
    ): array {
        return $this->addContact(self::contactArguments(get_defined_vars()));
    }

    #[McpTool(
        name: 'contacts_update',
        description: 'Omit unchanged fields. Clear with null, false or "". Dates: YYYY-MM-DD.'
    )]
    #[Schema(
        definition: [
            ...self::CONTACT_SCHEMA,
            'minProperties' => 2,
            'properties' => ['id' => ['type' => 'string', 'minLength' => 1], ...self::CONTACT_INPUT],
            'required' => ['id']
        ]
    )]
    public function contactsUpdate(
        string $id,
        string|bool|stdClass|null $display_name = new stdClass(),
        string|bool|stdClass|null $email = new stdClass(),
        string|bool|stdClass|null $mobile_phone = new stdClass(),
        string|bool|stdClass|null $company_name = new stdClass(),
        string|bool|stdClass|null $job_title = new stdClass(),
        string|bool|stdClass|null $first_name = new stdClass(),
        string|bool|stdClass|null $middle_name = new stdClass(),
        string|bool|stdClass|null $last_name = new stdClass(),
        string|bool|stdClass|null $title = new stdClass(),
        string|bool|stdClass|null $suffix = new stdClass(),
        string|bool|stdClass|null $nickname = new stdClass(),
        string|bool|stdClass|null $yomi_given_name = new stdClass(),
        string|bool|stdClass|null $yomi_surname = new stdClass(),
        string|bool|stdClass|null $yomi_company_name = new stdClass(),
        string|bool|stdClass|null $department = new stdClass(),
        string|bool|stdClass|null $office_location = new stdClass(),
        string|bool|stdClass|null $manager = new stdClass(),
        string|bool|stdClass|null $assistant_name = new stdClass(),
        string|bool|stdClass|null $im_address = new stdClass(),
        string|bool|stdClass|null $url = new stdClass(),
        string|bool|stdClass|null $personal_url = new stdClass(),
        string|bool|stdClass|null $spouse_name = new stdClass(),
        string|bool|stdClass|null $hobby = new stdClass(),
        string|bool|stdClass|null $location = new stdClass(),
        string|bool|stdClass|null $birthday = new stdClass(),
        string|bool|stdClass|null $anniversary = new stdClass(),
        string|bool|stdClass|null $notes = new stdClass(),
        array|string|bool|stdClass|null $emails = new stdClass(),
        array|string|bool|stdClass|null $phones = new stdClass(),
        array|string|bool|stdClass|null $addresses = new stdClass(),
        array|string|bool|stdClass|null $categories = new stdClass(),
        string|bool|stdClass|null $home_phone = new stdClass(),
        string|bool|stdClass|null $home_phone_2 = new stdClass(),
        string|bool|stdClass|null $business_phone = new stdClass(),
        string|bool|stdClass|null $business_phone_2 = new stdClass(),
        string|bool|stdClass|null $car_phone = new stdClass(),
        string|bool|stdClass|null $other_phone = new stdClass(),
        string|bool|stdClass|null $primary_phone = new stdClass(),
        string|bool|stdClass|null $pager = new stdClass(),
        string|bool|stdClass|null $business_fax = new stdClass(),
        string|bool|stdClass|null $home_fax = new stdClass(),
        string|bool|stdClass|null $other_fax = new stdClass(),
        string|bool|stdClass|null $company_main_phone = new stdClass(),
        string|bool|stdClass|null $callback = new stdClass(),
        string|bool|stdClass|null $radio_phone = new stdClass(),
        string|bool|stdClass|null $telex = new stdClass(),
        string|bool|stdClass|null $tty_tdd_phone = new stdClass(),
        string|bool|stdClass|null $assistant_phone = new stdClass(),
        string|bool|stdClass|null $isdn = new stdClass()
    ): array {
        return $this->updateContact($id, self::contactArguments(get_defined_vars()));
    }

    private static function contactArguments(array $arguments): array
    {
        unset($arguments['id']);
        // Simplemcp fills in every default and decodes JSON objects as arrays, never as stdClass.
        return array_filter($arguments, static fn(mixed $value): bool => !($value instanceof stdClass));
    }

    #[McpTool(name: 'contacts_delete')]
    public function contactsDelete(string $id): array
    {
        $this->removeContact(id: $id);
        return ['deleted' => true, 'id' => $id];
    }

    #[McpTool(name: 'trusted_senders_list', description: 'List safe email addresses and domains for this mailbox.')]
    public function trustedSendersList(): array
    {
        return ['items' => $this->getTrustedSenders()];
    }

    #[McpTool(name: 'trusted_senders_add', description: 'Trust one email address or an entire domain.')]
    public function trustedSendersAdd(string $sender): array
    {
        $this->addTrustedSender($sender);
        return ['sender' => $sender, 'listed' => true];
    }

    #[McpTool(name: 'trusted_senders_remove', description: 'Remove one address or domain from the safe senders list.')]
    public function trustedSendersRemove(string $sender): array
    {
        $this->removeTrustedSender($sender);
        return ['sender' => $sender, 'listed' => false];
    }

    #[McpTool(name: 'calendar_list_events')]
    public function calendarListEvents(?string $start = null, ?string $end = null, ?int $limit = null): array
    {
        return ['items' => $this->getCalendarEvents(start: $start, end: $end, limit: $limit ?? 25)];
    }

    #[McpTool(name: 'calendar_create_event')]
    public function calendarCreateEvent(
        string $subject,
        string $start,
        string $end,
        ?string $timezone = 'UTC',
        ?string $location = null,
        ?string $body = null
    ): array {
        return $this->addCalendarEvent([
            'subject' => $subject,
            'start' => $start,
            'end' => $end,
            'timezone' => $timezone ?? 'UTC',
            'location' => $location,
            'body' => $body
        ]);
    }

    #[McpTool(name: 'calendar_update_event')]
    public function calendarUpdateEvent(
        string $id,
        ?string $subject = null,
        ?string $start = null,
        ?string $end = null,
        ?string $timezone = 'UTC',
        ?string $location = null,
        ?string $body = null
    ): array {
        return $this->updateCalendarEvent(id: $id, data: array_filter([
            'subject' => $subject,
            'start' => $start,
            'end' => $end,
            'timezone' => $timezone ?? 'UTC',
            'location' => $location,
            'body' => $body
        ], fn(mixed $value): bool => $value !== null));
    }

    #[McpTool(name: 'calendar_delete_event')]
    public function calendarDeleteEvent(string $id): array
    {
        $this->removeCalendarEvent(id: $id);
        return ['deleted' => true, 'id' => $id];
    }

    #[McpTool(name: 'todo_list_lists')]
    public function todoListLists(): array
    {
        return ['items' => $this->getTodoLists()];
    }

    #[McpTool(name: 'todo_list_tasks')]
    public function todoListTasks(?string $list_id = null): array
    {
        return ['items' => $this->getTodoTasks(list_id: $list_id)];
    }

    #[McpTool(name: 'todo_create_task')]
    public function todoCreateTask(string $list_id, string $title, ?string $body = null, ?string $due = null): array
    {
        return $this->addTodoTask(
            list_id: $list_id,
            data: [
                'title' => $title,
                'body' => $body,
                'due' => $due
            ]
        );
    }

    #[McpTool(name: 'todo_update_task')]
    public function todoUpdateTask(
        string $list_id,
        string $id,
        ?string $title = null,
        ?string $body = null,
        ?string $status = null,
        ?string $due = null
    ): array {
        return $this->updateTodoTask(list_id: $list_id, id: $id, data: array_filter([
            'title' => $title,
            'body' => $body,
            'status' => $status,
            'due' => $due
        ], fn(mixed $value): bool => $value !== null));
    }

    #[McpTool(name: 'todo_delete_task')]
    public function todoDeleteTask(string $list_id, string $id): array
    {
        $this->removeTodoTask(list_id: $list_id, id: $id);
        return ['deleted' => true, 'id' => $id, 'list_id' => $list_id];
    }

    public static function normalizeGraphContact(array $contact): array
    {
        $result = ['id' => (string) ($contact['id'] ?? '')];
        foreach (self::CONTACT_FIELDS as $key => $field) {
            $result[$key] = (string) ($contact[$field] ?? '');
        }
        $properties = self::contactProperties($contact);
        $property = static fn(string $id): string => (string) ($properties[strtolower($id)] ?? '');
        foreach (self::CONTACT_PROPERTIES as $key => $id) {
            $result[$key] = $property($id);
        }
        $result['birthday'] = substr((string) ($contact['birthday'] ?? ''), offset: 0, length: 10);
        $anniversary = $property(self::ANNIVERSARY_LOCAL) ?: $property(self::ANNIVERSARY);
        $result['anniversary'] = substr($anniversary, offset: 0, length: 10);
        $result['im_address'] = (string) ($contact['imAddresses'][0] ?? '');

        $result['emails'] = [];
        $emails = array_map(static fn(string $field): mixed => $contact[$field] ?? null, self::EMAIL_FIELDS);
        if ($emails === [null, null, null]) {
            $emails = $contact['emailAddresses'] ?? [];
        }
        foreach ($emails as $index => $email) {
            $address = is_array($email) ? $email['address'] ?? '' : (string) $email;
            if ($address !== '') {
                $result['emails'][$index] = $address;
            }
        }
        $hasNumber = static fn(?string $value): bool => $value !== null && $value !== '';
        foreach (self::PHONE_PAIRS as $key => $ids) {
            // The collection can omit empty slots or return the two numbers in a different order.
            $numbers = array_filter($contact[$key . 'Phones'] ?? [], $hasNumber);
            $slots = array_filter(array_map($property, array_values($ids)), $hasNumber);
            $result['phones'][$key] = count($slots) >= count($numbers) ? $slots : $numbers;
        }
        $result['phones']['mobile'] = self::stringList($contact['mobilePhone'] ?? null);
        foreach (self::PHONE_PROPERTIES as $key => [, $id]) {
            $result['phones'][$key] = self::stringList($property($id));
        }
        $result['addresses'] = [];
        foreach (self::ADDRESSES as $type => $field) {
            foreach (self::ADDRESS_FIELDS as $key => $part) {
                $value = (string) ($contact[$field][$part] ?? '');
                if ($value !== '') {
                    $result['addresses'][$type][$key] = $value;
                }
            }
        }
        $result['categories'] = self::stringList($contact['categories'] ?? []);
        $result['raw'] = $contact;
        return $result;
    }

    public static function contactMatchesQuery(array $contact, ?string $query): bool
    {
        $query = mb_strtolower(trim((string) $query));
        if ($query === '') {
            return true;
        }
        unset($contact['id'], $contact['raw']);
        $haystack = [];
        array_walk_recursive($contact, static function (?string $value) use (&$haystack): void {
            $haystack[] = $value;
        });
        return str_contains(mb_strtolower(implode(' ', $haystack)), $query);
    }

    public static function normalizeGraphEvent(array $event): array
    {
        return [
            'id' => (string) ($event['id'] ?? ''),
            'subject' => (string) ($event['subject'] ?? ''),
            'start' => (string) ($event['start']['dateTime'] ?? ''),
            'end' => (string) ($event['end']['dateTime'] ?? ''),
            'timezone' => (string) ($event['start']['timeZone'] ?? $event['end']['timeZone'] ?? ''),
            'location' => (string) ($event['location']['displayName'] ?? ''),
            'attendees' => self::normalizeAttendees($event['attendees'] ?? []),
            'organizer' => (string) ($event['organizer']['emailAddress']['address'] ?? ''),
            'is_all_day' => (bool) ($event['isAllDay'] ?? false),
            'web_link' => (string) ($event['webLink'] ?? ''),
            'categories' => self::stringList($event['categories'] ?? []),
            'raw' => $event
        ];
    }

    public static function normalizeGraphTodoList(array $list): array
    {
        return [
            'id' => (string) ($list['id'] ?? ''),
            'name' => (string) ($list['displayName'] ?? ''),
            'wellknown_name' => (string) ($list['wellknownListName'] ?? ''),
            'raw' => $list
        ];
    }

    public static function normalizeGraphTodoTask(array $task, ?string $list_id = null): array
    {
        return [
            'id' => (string) ($task['id'] ?? ''),
            'list_id' => (string) ($list_id ?? ''),
            'title' => (string) ($task['title'] ?? ''),
            'status' => (string) ($task['status'] ?? ''),
            'importance' => (string) ($task['importance'] ?? ''),
            'due' => (string) ($task['dueDateTime']['dateTime'] ?? ''),
            'timezone' => (string) ($task['dueDateTime']['timeZone'] ?? ''),
            'body' => (string) ($task['body']['content'] ?? ''),
            'body_type' => (string) ($task['body']['contentType'] ?? ''),
            'completed' => (string) ($task['completedDateTime']['dateTime'] ?? ''),
            'raw' => $task
        ];
    }

    private function envConfig(): array
    {
        return [
            'tenant_id' => getenv('EXCHANGEHELPER_GRAPH_TENANT_ID') ?: null,
            'client_id' => getenv('EXCHANGEHELPER_GRAPH_CLIENT_ID') ?: null,
            'client_secret' => getenv('EXCHANGEHELPER_GRAPH_CLIENT_SECRET') ?: null,
            'user_id' => getenv('EXCHANGEHELPER_GRAPH_USER_ID') ?: null
        ];
    }

    private function loadEnvFile(): void
    {
        $env_path = $this->findEnvPath();
        if ($env_path === null) {
            return;
        }
        $lines = file($env_path, FILE_IGNORE_NEW_LINES | FILE_SKIP_EMPTY_LINES);
        if ($lines === false) {
            throw new RuntimeException('exchangehelper: failed to read .env.');
        }
        foreach ($lines as $line) {
            $line = trim($line);
            if ($line === '' || str_starts_with($line, '#') || !str_contains($line, '=')) {
                continue;
            }
            [$key, $value] = explode('=', $line, 2);
            $key = trim($key);
            $value = trim($value);
            if ($key === '' || getenv($key) !== false) {
                continue;
            }
            if (
                (str_starts_with($value, '"') && str_ends_with($value, '"')) ||
                (str_starts_with($value, "'") && str_ends_with($value, "'"))
            ) {
                $value = substr($value, 1, -1);
            }
            putenv($key . '=' . $value);
            $_ENV[$key] = $value;
            $_SERVER[$key] = $value;
        }
    }

    private function findEnvPath(): ?string
    {
        $explicit_path = getenv('EXCHANGEHELPER_ENV_PATH');
        if (is_string($explicit_path) && $explicit_path !== '') {
            if (!is_file($explicit_path)) {
                throw new RuntimeException('exchangehelper: EXCHANGEHELPER_ENV_PATH does not point to a readable .env file.');
            }
            return $explicit_path;
        }

        $directories = [];
        $cwd = getcwd();
        if (is_string($cwd) && $cwd !== '') {
            $directories[] = $cwd;
        }
        $script_filename = $_SERVER['SCRIPT_FILENAME'] ?? '';
        if (is_string($script_filename) && $script_filename !== '') {
            $directories[] = dirname($script_filename);
        }

        foreach (array_values(array_unique($directories)) as $directory) {
            $env_path = $this->findEnvPathInAncestors($directory);
            if ($env_path !== null) {
                return $env_path;
            }
        }
        return null;
    }

    private function findEnvPathInAncestors(string $directory): ?string
    {
        $directory = realpath($directory);
        if ($directory === false) {
            return null;
        }
        while (true) {
            $env_path = $directory . '/.env';
            if (is_file($env_path)) {
                return $env_path;
            }
            $parent = dirname($directory);
            if ($parent === $directory) {
                return null;
            }
            $directory = $parent;
        }
    }

    private function filterContacts(array $contacts, ?string $query): array
    {
        return array_values(
            array_filter($contacts, static fn(array $contact): bool => self::contactMatchesQuery($contact, $query))
        );
    }

    private function normalizeLimit(int $limit): int
    {
        return max(1, min(999, $limit));
    }

    private function graphCollection(string $path, array $query = []): array
    {
        $items = [];
        $next = $this->buildGraphUrl($path, $query);
        while ($next !== null) {
            $response = $this->graphRequest('GET', $next);
            foreach ($response['value'] ?? [] as $item) {
                if (is_array($item)) {
                    $items[] = $item;
                }
            }
            $next = isset($response['@odata.nextLink']) && is_string($response['@odata.nextLink']) ? $response['@odata.nextLink'] : null;
        }
        return $items;
    }

    private function graphRequest(string $method, string $path, ?array $body = null, array $query = []): array
    {
        $url = str_starts_with($path, 'https://') ? $path : $this->buildGraphUrl($path, $query);
        $headers = [
            'Authorization: Bearer ' . $this->getAccessToken('https://graph.microsoft.com/.default'),
            'Accept: application/json'
        ];
        if ($body !== null) {
            $headers[] = 'Content-Type: application/json';
        }

        return $this->request(
            service: 'graph',
            method: $method,
            url: $url,
            headers: $headers,
            body: $body === null ? null : json_encode($body, JSON_THROW_ON_ERROR)
        );
    }

    private function request(string $service, string $method, string $url, array $headers, ?string $body): array
    {
        $curl = curl_init($url);
        if ($curl === false) {
            throw new RuntimeException('exchangehelper: failed to initialize curl.');
        }
        curl_setopt_array($curl, [
            CURLOPT_RETURNTRANSFER => true,
            CURLOPT_CUSTOMREQUEST => $method,
            CURLOPT_HTTPHEADER => $headers,
            CURLOPT_TIMEOUT => 60
        ]);
        if ($body !== null) {
            curl_setopt($curl, CURLOPT_POSTFIELDS, $body);
        }
        $response = curl_exec($curl);
        $status = (int) curl_getinfo($curl, CURLINFO_RESPONSE_CODE);
        $error = curl_error($curl);

        if ($response === false) {
            throw new RuntimeException('exchangehelper: ' . $service . ' request failed: ' . $error);
        }
        if ($status < 200 || $status >= 300) {
            $details = $service === 'graph' ? ': ' . $response : '';
            throw new RuntimeException(
                'exchangehelper: ' . $service . ' request failed with HTTP ' . $status . $details
            );
        }
        if ($response === '' || $status === 204) {
            return [];
        }

        $decoded = json_decode($response, associative: true, flags: JSON_THROW_ON_ERROR);
        return is_array($decoded) ? $decoded : [];
    }

    private function buildGraphUrl(string $path, array $query = []): string
    {
        $base = self::DEFAULT_GRAPH_BASE_URL;
        $url = $base . '/' . ltrim($path, '/');
        $query = array_filter($query, fn(mixed $value): bool => $value !== null && $value !== '');
        if ($query === []) {
            return $url;
        }
        return $url . '?' . http_build_query($query, '', '&', PHP_QUERY_RFC3986);
    }

    private function userPath(string $suffix): string
    {
        $user_id = (string) ($this->config['user_id'] ?? '');
        if ($user_id === '' || $user_id === 'me') {
            throw new RuntimeException('exchangehelper: EXCHANGEHELPER_GRAPH_USER_ID must be a concrete user id or email address for server-to-server access.');
        }
        return '/users/' . rawurlencode($user_id) . $suffix;
    }

    private function getAccessToken(string $scope): string
    {
        $now = time();
        if (($this->accessTokens[$scope]['expires_at'] ?? 0) > $now) {
            return $this->accessTokens[$scope]['access_token'];
        }

        $tenant_id = (string) ($this->config['tenant_id'] ?? '');
        $client_id = (string) ($this->config['client_id'] ?? '');
        $client_secret = (string) ($this->config['client_secret'] ?? '');
        if ($tenant_id === '' || $client_id === '' || $client_secret === '') {
            throw new RuntimeException('exchangehelper: missing graph credentials in root .env.');
        }

        $payload = [
            'client_id' => $client_id,
            'client_secret' => $client_secret,
            'grant_type' => 'client_credentials',
            'scope' => $scope
        ];

        $decoded = $this->request(
            service: 'token',
            method: 'POST',
            url: 'https://login.microsoftonline.com/' . rawurlencode($tenant_id) . '/oauth2/v2.0/token',
            headers: ['Content-Type: application/x-www-form-urlencoded'],
            body: http_build_query($payload, arg_separator: '&', encoding_type: PHP_QUERY_RFC3986)
        );
        if (!is_string($decoded['access_token'] ?? null) || $decoded['access_token'] === '') {
            throw new RuntimeException('exchangehelper: token response did not contain access_token.');
        }
        $this->accessTokens[$scope] = [
            'access_token' => $decoded['access_token'],
            'expires_at' => $now + (int) ($decoded['expires_in'] ?? 0)
        ];
        return $decoded['access_token'];
    }

    private function isEmailAddress(string $address): bool
    {
        return filter_var($address, FILTER_VALIDATE_EMAIL) !== false && strpbrk($address, characters: '*?,;') === false;
    }

    private function updateTrustedSender(string $sender, bool $add): void
    {
        if (
            !$this->isEmailAddress($sender) &&
            (!filter_var($sender, FILTER_VALIDATE_DOMAIN, FILTER_FLAG_HOSTNAME) ||
                !preg_match('/\.[a-z][a-z0-9-]*$/iD', $sender))
        ) {
            throw new RuntimeException('exchangehelper: expected one email address or domain.');
        }
        if ($this->hasTrustedSender($sender) === $add) {
            return;
        }

        // A plain list would replace all existing senders.
        $action = $add ? 'Add' : 'Remove';
        $this->exchangeRequest('Set-MailboxJunkEmailConfiguration', [
            'TrustedSendersAndDomains' => ['@odata.type' => '#Exchange.GenericHashTable', $action => $sender],
            'Confirm' => false
        ]);
        if ($this->hasTrustedSender($sender) !== $add) {
            throw new RuntimeException(
                'exchangehelper: safe sender update not confirmed. Check the list before retrying.'
            );
        }
    }

    private function hasTrustedSender(string $sender): bool
    {
        foreach ($this->getTrustedSenders() as $entry) {
            if (strcasecmp($entry, $sender) === 0) {
                return true;
            }
        }
        return false;
    }

    private function exchangeRequest(string $command, array $parameters = []): array
    {
        $mailbox = $this->config['user_id'] ?? '';
        $isEmail = $this->isEmailAddress($mailbox);
        if (!$isEmail && !preg_match('/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/iD', $mailbox)) {
            throw new RuntimeException(
                'exchangehelper: set EXCHANGEHELPER_GRAPH_USER_ID to a mailbox address or GUID.'
            );
        }
        $headers = [
            'Authorization: Bearer ' . $this->getAccessToken(self::EXCHANGE_BASE_URL . '/.default'),
            'Accept: application/json',
            'Content-Type: application/json; charset=utf-8',
            'X-ResponseFormat: JSON'
        ];
        if ($isEmail) {
            $headers[] = 'X-AnchorMailbox: UPN:' . $mailbox;
        }
        $input = ['CmdletName' => $command, 'Parameters' => ['Identity' => $mailbox] + $parameters];
        $tenant = rawurlencode($this->config['tenant_id']);
        $response = $this->request(
            service: 'exchange',
            method: 'POST',
            url: self::EXCHANGE_BASE_URL . '/adminapi/beta/' . $tenant . '/InvokeCommand',
            headers: $headers,
            body: json_encode(['CmdletInput' => $input], JSON_THROW_ON_ERROR)
        );
        if (isset($response['error'])) {
            throw new RuntimeException('exchangehelper: ' . $command . ' failed.');
        }
        return $response;
    }

    private static function contactProperties(array $contact): array
    {
        return array_change_key_case(array_column($contact['singleValueExtendedProperties'] ?? [], 'value', 'id'));
    }

    private static function phoneProperties(): array
    {
        return array_merge(...array_values(self::PHONE_PAIRS)) + array_column(self::PHONE_PROPERTIES, 1, 0);
    }

    private static function contactQuery(?int $limit = null): array
    {
        $ids = [
            ...array_values(self::CONTACT_PROPERTIES),
            self::ANNIVERSARY,
            self::ANNIVERSARY_LOCAL,
            ...array_values(self::phoneProperties())
        ];
        $query = ['$expand' => "singleValueExtendedProperties(\$filter=id eq '" . implode("' or id eq '", $ids) . "')"];
        if ($limit === null) {
            return $query;
        }
        $fields = [
            'id',
            'categories',
            'birthday',
            'imAddresses',
            'emailAddresses',
            'homePhones',
            'businessPhones',
            'mobilePhone',
            ...array_values(self::CONTACT_FIELDS),
            ...self::EMAIL_FIELDS,
            ...array_values(self::ADDRESSES)
        ];
        return $query + ['$top' => $limit, '$select' => implode(',', $fields)];
    }

    private static function contactValue(mixed $value): ?string
    {
        if (in_array($value, self::CLEAR_VALUES, strict: true)) {
            return null;
        }
        if (!is_string($value) && !is_int($value)) {
            throw new RuntimeException('exchangehelper: expected a contact field value.');
        }
        return (string) $value;
    }

    private static function contactSlots(mixed $values, ?int $count = null): array
    {
        if (in_array($values, self::CLEAR_VALUES, strict: true)) {
            return [];
        }
        $values = is_array($values) ? $values : [$values];
        $count ??= count($values);
        foreach ($values as $index => $value) {
            if (!is_int($index) || $index < 0 || $index >= $count) {
                throw new RuntimeException('exchangehelper: invalid contact field position.');
            }
            $values[$index] = self::contactValue($value);
        }
        ksort($values);
        return $values;
    }

    private function buildGraphContact(array $data, bool $update = false): array
    {
        $phoneProperties = self::phoneProperties();
        $unknown = array_diff_key($data, self::CONTACT_INPUT, ['id' => true, 'raw' => true]);
        if ($unknown !== []) {
            throw new RuntimeException('exchangehelper: unsupported contact field: ' . array_key_first($unknown));
        }
        $contact = [];
        $properties = [];
        foreach (array_intersect_key($data, self::CONTACT_FIELDS) as $key => $value) {
            $contact[self::CONTACT_FIELDS[$key]] = self::contactValue($value);
        }
        foreach (array_intersect_key($data, self::CONTACT_PROPERTIES) as $key => $value) {
            $properties[self::CONTACT_PROPERTIES[$key]] = self::contactValue($value) ?? '';
        }
        foreach (['birthday', 'anniversary'] as $key) {
            if (!array_key_exists($key, $data)) {
                continue;
            }
            $date = self::contactValue($data[$key]);
            $parsed = $date === null ? null : \DateTimeImmutable::createFromFormat('!Y-m-d', $date);
            if ($parsed === false || $parsed?->format('Y-m-d') !== $date) {
                throw new RuntimeException('exchangehelper: expected a date in YYYY-MM-DD format.');
            }
            $midnight = $date === null ? null : $date . 'T00:00:00Z';
            if ($key === 'birthday') {
                $contact['birthday'] = $midnight;
                continue;
            }
            // MS-OXOCNTC 2.2.1.5 stores both 11:59 UTC and the local calendar date at midnight.
            $properties[self::ANNIVERSARY] = $date === null ? null : $date . 'T11:59:00Z';
            $properties[self::ANNIVERSARY_LOCAL] = $midnight;
        }
        if (array_key_exists('im_address', $data)) {
            $address = self::contactValue($data['im_address']);
            $contact['imAddresses'] = $address === null ? [] : [$address];
        }
        if (array_key_exists('categories', $data)) {
            $contact['categories'] = self::stringList(self::contactSlots($data['categories']));
        }
        if (array_key_exists('email', $data)) {
            if (array_key_exists('emails', $data)) {
                throw new RuntimeException('exchangehelper: use either email or emails.');
            }
            $data['emails'] = [$data['email']];
        }
        if (array_key_exists('emails', $data)) {
            $emails = self::contactSlots($data['emails'], count(self::EMAIL_FIELDS));
            if ($emails === []) {
                $contact += array_fill_keys(self::EMAIL_FIELDS, value: null);
            }
            foreach ($emails as $index => $email) {
                $contact[self::EMAIL_FIELDS[$index]] = $email === null ? null : ['address' => $email, 'name' => $email];
            }
        }
        $individualPhones = array_intersect_key($data, $phoneProperties);
        if (
            array_key_exists('phones', $data) &&
            ($individualPhones !== [] || array_key_exists('mobile_phone', $data))
        ) {
            throw new RuntimeException('exchangehelper: use either individual phone fields or phones.');
        }
        if (array_key_exists('mobile_phone', $data)) {
            $contact['mobilePhone'] = self::contactValue($data['mobile_phone']);
        }
        foreach ($individualPhones as $field => $value) {
            $properties[$phoneProperties[$field]] = self::contactValue($value) ?? '';
        }
        if (array_key_exists('phones', $data)) {
            $phones = $data['phones'];
            if (in_array($phones, self::CLEAR_VALUES, strict: true)) {
                $phones = [];
            }
            if (
                !is_array($phones) ||
                array_diff_key($phones, self::PHONE_PAIRS, self::PHONE_PROPERTIES, ['private' => 1, 'mobile' => 1])
            ) {
                throw new RuntimeException('exchangehelper: invalid phone type.');
            }
            if (array_key_exists('private', $phones)) {
                if (array_key_exists('home', $phones)) {
                    throw new RuntimeException('exchangehelper: use either home or private.');
                }
                $phones['home'] = $phones['private'];
            }
            foreach (self::PHONE_PAIRS as $key => $ids) {
                $numbers = self::contactSlots($phones[$key] ?? [], 2);
                if (!isset($numbers[0]) && isset($numbers[1])) {
                    [$first, $second] = array_values($ids);
                    $properties[$first] = '';
                    $properties[$second] = $numbers[1];
                    continue;
                }
                $contact[$key . 'Phones'] = array_filter($numbers, static fn(?string $value): bool => $value !== null);
            }
            $contact['mobilePhone'] = self::contactSlots($phones['mobile'] ?? [], 1)[0] ?? null;
            foreach (self::PHONE_PROPERTIES as $key => [, $id]) {
                $properties[$id] = self::contactSlots($phones[$key] ?? [], 1)[0] ?? '';
            }
        }
        if (array_key_exists('addresses', $data)) {
            $addresses = $data['addresses'];
            if (in_array($addresses, self::CLEAR_VALUES, strict: true)) {
                $addresses = array_fill_keys(array_keys(self::ADDRESSES), value: null);
            }
            if (!is_array($addresses) || array_diff_key($addresses, self::ADDRESSES)) {
                throw new RuntimeException('exchangehelper: invalid address type.');
            }
            foreach ($addresses as $type => $address) {
                if (in_array($address, self::CLEAR_VALUES, strict: true)) {
                    $address = array_fill_keys(array_keys(self::ADDRESS_FIELDS), value: null);
                }
                if (!is_array($address) || array_diff_key($address, self::ADDRESS_FIELDS)) {
                    throw new RuntimeException('exchangehelper: invalid address field.');
                }
                foreach ($address as $key => $value) {
                    $part = self::contactValue($value);
                    if ($update || $part !== null) {
                        $contact[self::ADDRESSES[$type]][self::ADDRESS_FIELDS[$key]] = $part;
                    }
                }
            }
        }
        foreach ($properties as $id => $value) {
            if ($update || ($value !== '' && $value !== null)) {
                $contact['singleValueExtendedProperties'][] = ['id' => $id, 'value' => $value];
            }
        }
        if (!$update) {
            $contact = array_filter($contact, static fn(mixed $value): bool => $value !== null && $value !== []);
        }
        if ($contact === []) {
            throw new RuntimeException('exchangehelper: no contact fields supplied.');
        }
        return $contact;
    }

    private function buildGraphEvent(array $data): array
    {
        $timezone = (string) ($data['timezone'] ?? 'UTC');
        $event = [];
        if (array_key_exists('subject', $data)) {
            $event['subject'] = $data['subject'];
        }
        if (array_key_exists('start', $data)) {
            $event['start'] = ['dateTime' => $data['start'], 'timeZone' => $timezone];
        }
        if (array_key_exists('end', $data)) {
            $event['end'] = ['dateTime' => $data['end'], 'timeZone' => $timezone];
        }
        if (array_key_exists('location', $data)) {
            $event['location'] = ['displayName' => $data['location']];
        }
        if (array_key_exists('body', $data)) {
            $event['body'] = ['contentType' => 'text', 'content' => $data['body']];
        }
        if (array_key_exists('attendees', $data)) {
            $event['attendees'] = array_map(
                fn(string $email): array => [
                    'emailAddress' => ['address' => $email, 'name' => $email],
                    'type' => 'required'
                ],
                self::stringList($data['attendees'])
            );
        }
        if (array_key_exists('is_all_day', $data)) {
            $event['isAllDay'] = (bool) $data['is_all_day'];
        }
        if (array_key_exists('categories', $data)) {
            $event['categories'] = self::stringList($data['categories']);
        }
        return $event;
    }

    private function buildGraphTodoTask(array $data): array
    {
        $task = [];
        if (array_key_exists('title', $data)) {
            $task['title'] = $data['title'];
        }
        if (array_key_exists('status', $data)) {
            $task['status'] = $data['status'];
        }
        if (array_key_exists('importance', $data)) {
            $task['importance'] = $data['importance'];
        }
        if (array_key_exists('body', $data) && $data['body'] !== null) {
            $task['body'] = ['contentType' => 'text', 'content' => $data['body']];
        }
        if (array_key_exists('due', $data) && $data['due'] !== null) {
            $task['dueDateTime'] = [
                'dateTime' => $data['due'],
                'timeZone' => (string) ($data['timezone'] ?? 'UTC')
            ];
        }
        return $task;
    }

    private static function normalizeAttendees(mixed $attendees): array
    {
        if (!is_array($attendees)) {
            return [];
        }
        $result = [];
        foreach ($attendees as $attendee) {
            if (!is_array($attendee)) {
                continue;
            }
            $result[] = [
                'email' => (string) ($attendee['emailAddress']['address'] ?? ''),
                'name' => (string) ($attendee['emailAddress']['name'] ?? ''),
                'type' => (string) ($attendee['type'] ?? ''),
                'status' => (string) ($attendee['status']['response'] ?? '')
            ];
        }
        return array_values(array_filter($result, fn(array $attendee): bool => $attendee['email'] !== '' || $attendee['name'] !== ''));
    }

    private static function stringList(mixed $value): array
    {
        if ($value === null || $value === '') {
            return [];
        }
        if (!is_array($value)) {
            $value = [$value];
        }
        $value = array_map(fn(mixed $item): string => trim((string) $item), $value);
        return array_values(array_unique(array_filter($value, fn(string $item): bool => $item !== '')));
    }
}
