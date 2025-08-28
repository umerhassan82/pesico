<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;
use Maatwebsite\Excel\Facades\Excel;
use PhpOffice\PhpSpreadsheet\IOFactory;

class UploadController extends Controller
{
    public function store(Request $request)
    {
        $validated = $request->validate([
            'file' => ['required', 'file', 'mimes:xlsx,xls,csv'],
        ]);

        // Save file
        $path = $request->file('file')->store('uploads', 'public');
        $filePath = storage_path('app/public/' . $path);

        // Read spreadsheet
        $spreadsheet = IOFactory::load($filePath);
        $sheet = $spreadsheet->getActiveSheet();
        $rows = $sheet->toArray(null, true, true, true);

        if (empty($rows) || count($rows) < 2) {
            return back()->with('error', 'No data rows found.');
        }

        // Header map (A=>col name etc.)
        $headerRow = array_shift($rows);
        $header = [];
        foreach ($headerRow as $col => $name) {
            $name = trim((string)$name);
            if ($name !== '') $header[$name] = $col;
        }

        $requireCol = 'Customer Match #';
        if (!isset($header[$requireCol])) {
            return back()->with('error', "Required column '{$requireCol}' not found in Excel.");
        }

        // Helper: fetch cell by Excel header name
        $cell = function (array $row, string $colName) use ($header) {
            if (!isset($header[$colName])) return null;
            $val = $row[$header[$colName]] ?? null;
            $val = is_string($val) ? trim($val) : $val;
            return ($val === '' || $val === null) ? null : $val;
        };

        // Helper: SQL string escape (quote everything for safety)
        $sqlize = function ($v) {
            if ($v === null) return 'NULL';
            $v = (string)$v;
            $v = str_replace("'", "''", $v);
            return "'{$v}'";
        };

        // Exact column order from your sample (109 columns, do not change)
        $cols = [
            'moa',
            'city',
            'moun',
            'TaxId',
            'erpID',
            'image',
            'oo_id',
            'payee',
            'state',
            'addrId',
            'gtmuId',
            'locale',
            'onhold',
            'siteId',
            'survey',
            'TaxType',
            'country',
            'edoFlag',
            'routeId',
            'afhStore',
            'currency',
            'division',
            'latitude',
            'nickName',
            'segments',
            'testUser',
            'IsDefault',
            'PriceList',
            'VATNumber',
            'loginName',
            'longitude',
            'routeType',
            'storeName',
            'waConsent',
            'PriceGroup',
            'countyName',
            'cutoffTime',
            'locationId',
            'oo_classId',
            'postalCode',
            'showCredit',
            'CompanyCode',
            'addressType',
            'billingType',
            'companyName',
            'creditBlock',
            'hasSugerTax',
            'taxAreaCode',
            'AddressLine1',
            'AddressLine2',
            'activeStatus',
            'businessType',
            'checkDefault',
            'customerType',
            'deliveryDays',
            'isRegistered',
            'oo_className',
            'platformType',
            'segmentation',
            'bevSalesBlock',
            'executionType',
            'is3PdCustomer',
            'returnAllowed',
            'snxSalesBlock',
            'bannerVideoURL',
            'buildingNumber',
            'countryIsoName',
            'customerUniqId',
            'customerUserId',
            'drsEligibility',
            'everRegistered',
            'lastActiveDate',
            'parentMemberid',
            'afhCustomerType',
            'deliveryService',
            'distributorCode',
            'distributorName',
            'salesOfficeCode',
            'salesOfficeName',
            'paymentsTermCode',
            'salesBlockStatus',
            'salesChannelCode',
            'CustomerRefNumber',
            'appliedPromotions',
            'businessModelCode',
            'creditLimitAmount',
            'isQuantumCustomer',
            'paymentMethodCode',
            'salesOrganization',
            'classificationCode',
            'customerAttribute1',
            'deletedRewardsPoint',
            'digitalPlatformType',
            'distributionChannel',
            'stateOrProvinceCode',
            'stateOrProvinceName',
            'VATRegisterationDate',
            'distributionCenterId',
            'relationShipTypeCode',
            'decreaseToCashAllowed',
            'is3pdCustomerMigrated',
            'storeRegistrationDate',
            'classificationTypeCode',
            'PhoneNumberContactPoint',
            'relationShipToCustomerId',
            'isQuantumCustomerMigrated',
            'businessSegmentationNodeCode',
            'RewardsEngineApplicationUserId',
            'salesVolumeClassificationValue'
        ];

        // Defaults EXACTLY as in your sample (index aligns with $cols)
        $defaults = [
            '100.0',
            'LIBERTY HILL',
            '0.0',
            '4449106960',
            '2003745728',
            '1',
            '1001',
            '2003745728',
            'TX',
            '13420 W STATE HIGHWAY 29',
            '300',
            'en_US',
            '0',
            '13',
            'Sample Survey',
            'Standard',
            'USA',
            '0',
            '',
            '1',
            'USD',
            '01',
            '',
            'JIFFY',
            '',
            '0',
            '1',
            '',
            '',
            '',
            '',
            '',
            '',
            'JIFFY MART #3',
            '1',
            '',
            '',
            '12:00',
            '2933',
            'ErpCustomer',
            '78642-6285',
            '1',
            '',
            'Shipping',
            'CREDIT',
            '',
            '',
            '0',
            '',
            '13420 W STATE HIGHWAY 29',
            '',
            '0',
            'Retail',
            '0',
            'B2B',
            'Mon-Fri',
            '0',
            'ErpCustomer',
            'Online',
            '',
            '0',
            'Direct',
            '0',
            '0',
            '0',
            'http://example.com/video',
            '',
            'US',
            '2003745728',
            '',
            '0',
            '0',
            '2025-08-26',
            '',
            '',
            '',
            '',
            '',
            '',
            'Z001',
            '0',
            '',
            '1001092',
            '',
            '',
            '5000',
            '0',
            'CREDIT',
            'USPF',
            '',
            '',
            '',
            'WEB',
            '01',
            'TX',
            'Texas',
            '20250826',
            '2933',
            '',
            '0',
            '0',
            '20250826',
            '',
            '5125150504',
            '',
            '0',
            '',
            '',
            ''
        ];

        // Excel -> DB columns mapping (only these get overridden when cell has value)
        $excelToDb = [
            'Customer Match #'           => ['erpID', 'payee', 'customerUniqId'], // also used for objects.o_key
            'PBUS Cust #'                => ['moa'],
            'PBUS PGT Cust #'            => ['moun'],
            'PFUS Cust #'                => ['TaxId'],
            'BILLING_ADDR_LIN_1_TXT'     => ['AddressLine1'],
            'BILLING_ADDR_LIN_2_TXT'     => ['AddressLine2'],
            'BILLING_PSTL_BOX_VAL'       => ['addrId'],
            'BILLING_CITY_NM'            => ['city'],
            'BILLING_TERR_CDV'           => ['state', 'stateOrProvinceCode'],
            'BILLING_PSTL_AREA_VAL'      => ['__POSTAL_BASE'],
            'BILLING_EXTNDD_PSTL_AREA_VAL' => ['__POSTAL_EXT'],
            'BILLING_CTRY_ISO_CDV'       => ['countryIsoName'],
            'PRIMARY_EMAIL'              => ['loginName'],
            'PHONE'                      => ['PhoneNumberContactPoint'],
            'NAME'                       => ['storeName'],
            'PRFRD_PAYMT_MTHD'           => ['paymentMethodCode'],
            'DELIVERY_TYPE'              => ['deliveryService'],
            'TAX_REG_NUMBER'             => ['VATNumber'],
            'LOC_IDGTMU_ID'              => ['gtmuId'],
            'SALES_ORG'                  => ['salesOrganization'],
        ];

        // Quick lookup for index of each db column
        $idx = array_flip($cols);

        $sqlOut = [];

        foreach ($rows as $row) {
            $o_key = $cell($row, 'Customer Match #');
            if ($o_key === null) continue; // skip if no key

            // 1) INSERT into objects (fixed except o_key)
            $sql1 = "INSERT INTO `objects` (`o_key`,`o_path`,`o_type`,`o_classId`,`o_parentId`,`o_className`,`o_userOwner`,`o_creationDate`,`o_modificationDate`) VALUES (" .
                $sqlize($o_key) . ", '/SPAIN/ERP Customer/', 'object', 'ErpCustomer', 2351, 'ErpCustomer', 0, UNIX_TIMESTAMP(), UNIX_TIMESTAMP());";

            // 2) Build values for object_query_erpcustomer from defaults
            $vals = $defaults; // copy

            // temp holders to combine postal base+ext
            $postalBase = null;
            $postalExt  = null;

            foreach ($excelToDb as $excelCol => $targets) {
                $v = $cell($row, $excelCol);
                if ($v === null) continue;

                foreach ($targets as $t) {
                    if ($t === '__POSTAL_BASE') {
                        $postalBase = $v;
                        continue;
                    }
                    if ($t === '__POSTAL_EXT') {
                        $postalExt  = $v;
                        continue;
                    }
                    if (!isset($idx[$t])) continue;
                    $vals[$idx[$t]] = $v;
                }
            }

            // Combine postal code if provided (base[-ext])
            if ($postalBase !== null || $postalExt !== null) {
                $combined = $postalBase ?? '';
                if ($postalBase !== null && $postalExt !== null) {
                    // add dash only if ext not empty
                    $combined = rtrim($postalBase) . '-' . ltrim($postalExt);
                } elseif ($postalExt !== null && $postalBase === null) {
                    $combined = $postalExt; // if only ext present
                }
                $vals[$idx['postalCode']] = $combined;
            }

            // Also ensure o_key flows into mapped places even if ExcelToDb didn’t fire
            // (erpID, payee, customerUniqId) if they are still default different than o_key
            foreach (['erpID', 'payee', 'customerUniqId'] as $t) {
                if (isset($idx[$t]) && ($vals[$idx[$t]] === $defaults[$idx[$t]])) {
                    $vals[$idx[$t]] = $o_key;
                }
            }

            // Build INSERT #2
            $colsList = '`' . implode('`,`', $cols) . '`';
            $valuesList = implode(',', array_map($sqlize, $vals));
            $sql2 = "INSERT INTO `object_query_erpcustomer` ($colsList) VALUES ($valuesList);";

            $sqlOut[] = $sql1 . "\n" . $sql2;
        }

        // Write SQL file
        $sqlFile = storage_path('app/public/generated.sql');
        file_put_contents($sqlFile, implode("\n\n", $sqlOut));

        return response()->download($sqlFile)->deleteFileAfterSend();
    }
}
