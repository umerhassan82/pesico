<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;
use Maatwebsite\Excel\Facades\Excel;
use PhpOffice\PhpSpreadsheet\IOFactory;

class UploadController extends Controller
{
    public function store(Request $request)
    {
        // Save uploaded file
        $path = $request->file('file')->store('uploads', 'public');
        $filePath = storage_path('app/public/' . $path);

        // Load Excel file
        $spreadsheet = IOFactory::load($filePath);
        $sheet = $spreadsheet->getActiveSheet();
        $rows = $sheet->toArray();

        $sqlQueries = [];

        // Assuming first row is headers
        $header = array_map('trim', $rows[0]);
        $customerKeyIndex = array_search('Customer Match #', $header);

        if ($customerKeyIndex === false) {
            return back()->with('error', 'Customer Match # column not found in Excel.');
        }

        // Loop through rows (skip header)
        foreach (array_slice($rows, 1) as $row) {
            if (empty($row[$customerKeyIndex])) {
                continue;
            }

            $o_key = $row[$customerKeyIndex];

            $sql = "INSERT INTO `objects` (
            `o_key`, `o_path`, `o_type`, `o_classId`, `o_parentId`, 
            `o_className`, `o_userOwner`, `o_creationDate`, `o_modificationDate`
        ) VALUES (
            '{$o_key}', 
            '/SPAIN/ERP Customer/', 
            'object', 
            'ErpCustomer', 
            2351, 
            'ErpCustomer', 
            0, 
            UNIX_TIMESTAMP(), 
            UNIX_TIMESTAMP()
        );";

            $sqlQueries[] = $sql;
        }

        // For now, just return SQL queries as a file download
        $sqlFile = storage_path('app/public/generated.sql');
        file_put_contents($sqlFile, implode("\n", $sqlQueries));

        return response()->download($sqlFile)->deleteFileAfterSend();
    }
}
