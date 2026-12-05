<?php

declare(strict_types = 1);

return [
  [
    'name' => 'KeyringProfile_outlook365',
    'entity' => 'KeyringProfile',
    'cleanup' => 'unused',
    'update' => 'unmodified',
    'params' => [
      'version' => 4,
      'values' => [
        'name' => 'Outlook 365',
        'permissions' => [
          'access CiviCRM',
          'access AJAX API',
          'view all contacts',
          'edit all contacts',
          'add contacts',
          'view all activities',
          'edit groups',
        ],
      ],
      'match' => ['name'],
    ],
  ],
];
