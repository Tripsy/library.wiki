The Excel file read / write is based on the [PhpSpreadsheet](https://github.com/phpoffice/phpspreadsheet) library.

Open Excel file for update:

```
    $obj_excel = container()->make(Excel::class);
    
    $objWorksheet = container()->call([$obj_excel, 'open'], [
        'file_path' => $this->cfg->get('path.temp') . '/test.xls',
        'sheet' => 1, //If set load selected sheet
    ]);
    
    $objWorksheet->setCellValue('A1', 'New value`);
    
    TODO how do you write back now ?!!!
   
```

Save Excel file (xls OR xlsx):

```
    $obj_excel = container()->make(Excel::class);
    $obj_data_sheet = container()->make(DataSheet::class);

    container()->call([$obj_excel, 'save'], [
        'file_path' => $this->cfg->get('path.temp') . '/test.xls',
        'sheets' => [$obj_data_sheet],
    ]);
```

Download Excel file (xls OR xlsx):

```
    $obj_excel = container()->make(Excel::class);
    $obj_data_sheet = container()->make(DataSheet::class);
    $obj_data_properties = container()->make(DataProperties::class);
    $obj_data_properties->set('creator', 'David Gabriel');

    container()->call([$obj_excel, 'download'], [
        'file_name' => 'test.xls',
        'sheets' => [$obj_data_sheet],
        'properties' => $obj_data_properties
    ]);
```

The `properties` param are an optional parameter because it has default values. They can be updated:

```
    $obj_data_properties = container()->make(DataProperties::class);
    $obj_data_properties->set('creator', 'David Gabriel');
    $obj_data_properties->set('title', 'Sample Excel');
    $obj_data_properties->set('description', 'My first Excel file with data');
```

The `sheets` param is an array of `DataSheet` each of them having specific data: `title`, `columns`, `rows`, `filter`
Each `DataSheet` object can be updated as below:

```
$obj_data_sheet = container()->make(DataSheet::class);

$obj_data_sheet->set('title', 'My first sheet');
$obj_data_sheet->set('columns', [
    'id' => [
        'name' => 'ID',
        'size' => 8,
        'horizontal' => true,
    ],
    'name' => [
        'name' => 'Name',
    ],
    'category' => [
        'name' => 'Category',
    ],
    'amount' => [
        'name' => 'Amount',
    ]
]);

$obj_data_sheet->set('rows', [
    [
        'id' => 1, 
        'name' => 'A', 
        'category' => 'A1', 
        'amount' => [
            'value' => '23.55',
            'format' => '#,##0.00;[Red]-#,##0.00' //number; red for negative values
            'background' => 'ffe7ebfa'
        ]
    ],
    ['id' => 2, 'name' => 'B', 'category' => 'B1'],
    ['id' => 3, 'name' => 'C', 'category' => 'C1'],
]);
```

The `columns` & `rows` properties are array, and they can also be updated using the `push` method from `DataAbstract`:

```
    $obj_data_sheet->push('columns', [
        'name' => 'ID',
        'size' => 8,
        'horizontal' => true,
    ]);
    $obj_data_sheet->push('columns', [
        'name' => 'Name',
    ]);
    $obj_data_sheet->push('columns', [
        'name' => 'Category',
    ]);
```

Each entry from `columns` is an associative array, and the keys are used in the `rows` to assign data to each column.
The `name` key from `columns` is mandatory. The `size` and `horizontal` keys are used to style the header of columns; by default auto-size is ON and alignment is left.

The `rows` is also an array of arrays with data. Each "data" is an Excel row can contain values. The match with `columns` is made via the keys.
The value of a key can be string or array with mandatory key `value` and other attributes: `format`, `background`:

```
$obj_data_sheet->push('rows', [
    [
        'id' => 1, 
        'name' => 'A', 
        'category' => 'A1', 
        'amount' => [
            'value' => '23.55',
            'format' => '#,##0.00;[Red]-#,##0.00' //number; red for negative values
            'background' => 'ffe7ebfa'
        ]
    ],
]);
```

The `format` attribute can be used to style the cell. Some examples:

```
      0.00%;[Red]-0.00% 
      #,##0.00;[Red]-#,##0.00
      [$€ ]#,##0.00_-
      $#,##0_-
```

Convert an Excel file data to array:

```
    $obj_excel = container()->make(Excel::class);
    $obj_worksheet = $obj_excel->open($this->cfg->get('path.temp') . '/test.xls');
    $data = $obj_excel->convertToArray($obj_worksheet, ['A' => 'id', 'B' => 'name', 'C' => 'category', 'D' => 'amount'], 2, 99, ['id']);
```

 - The second param is an associative array with columns letter and corresponding key.
 - The third param indicate the starting row (note: 1 is usually the header); Four param is a limit for the rows to read.
 - The fourth param mentions the keys which have a required value, therefore if no value is found the parsing stops and gathered data is returned.
