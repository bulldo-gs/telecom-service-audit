<?php

declare(strict_types=1);

namespace Bulldogs\Telecom;

use InvalidArgumentException;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

final class ServiceAudit
{
    /** Compare unique account/service identities, allowing a service split across cost centres. */
    public function inspect(string $sourceCsv, string $workbook, string $sheetName): array
    {
        $reference = $this->readSource($sourceCsv);
        $reader = new Xlsx();
        $reader->setLoadSheetsOnly([$sheetName]);
        $book = $reader->load($workbook);
        try {
            $sheet = $book->getSheetByName($sheetName);
            if ($sheet === null) {
                throw new InvalidArgumentException('The requested worksheet was not found.');
            }
            return $this->review($sheet, $reference);
        } finally {
            $book->disconnectWorksheets();
        }
    }

    private function readSource(string $path): array
    {
        $handle = fopen($path, 'rb');
        if ($handle === false) {
            throw new InvalidArgumentException('The source CSV could not be opened.');
        }
        try {
            $header = fgetcsv($handle, 0, ',', '"', '');
            if (!$header) {
                throw new InvalidArgumentException('A source header is required.');
            }
            $header[0] = preg_replace('/^\xEF\xBB\xBF/', '', (string) $header[0]);
            $columns = $this->columns($header);
            $source = [];
            $line = 1;
            while (($row = fgetcsv($handle, 0, ',', '"', '')) !== false) {
                ++$line;
                if ($row === [null] || !$this->isService($row, $columns)) {
                    continue;
                }
                $account = $row[$columns['Account']] ?? '';
                $service = $row[$columns['Service']] ?? '';
                if (!is_string($account) || !is_string($service) || !ctype_digit($account) || !ctype_digit($service)) {
                    throw new InvalidArgumentException("Invalid reference identifiers at CSV record $line.");
                }
                $source[$account . '/' . $service] = false;
            }
            if (!$source) {
                throw new InvalidArgumentException('The source has no service records.');
            }
            return $source;
        } finally {
            fclose($handle);
        }
    }

    private function columns(array $headers): array
    {
        $map = [];
        foreach ($headers as $i => $name) {
            if (!in_array($name, ['Account', 'Service', 'Type'], true)) {
                continue;
            }
            if (isset($map[$name])) {
                throw new InvalidArgumentException("Duplicate $name header.");
            }
            $map[$name] = $i;
        }
        if (!isset($map['Account'], $map['Service'])) {
            throw new InvalidArgumentException('Headers must include Account and Service.');
        }
        return $map;
    }

    private function isService(array $row, array $columns): bool
    {
        return !isset($columns['Type']) || strcasecmp(trim((string) ($row[$columns['Type']] ?? '')), 'Service') === 0;
    }

    private function isText(string $type): bool
    {
        return in_array($type, [DataType::TYPE_STRING, DataType::TYPE_INLINE], true);
    }

    private function review(Worksheet $sheet, array $source): array
    {
        $head = [];
        $limit = Coordinate::columnIndexFromString($sheet->getHighestDataColumn(1));
        for ($i = 1; $i <= $limit; ++$i) {
            $cell = $sheet->getCell([$i, 1]);
            $head[$i] = $this->isText($cell->getDataType()) ? (string) $cell->getValue() : '';
        }
        $columns = $this->columns($head);
        $held = [];
        $exact = 0;
        for ($row = 2, $end = $sheet->getHighestDataRow(); $row <= $end; ++$row) {
            if (isset($columns['Type'])) {
                $typeCell = $sheet->getCell([$columns['Type'], $row]);
                if ($typeCell->getDataType() === DataType::TYPE_NULL) {
                    continue;
                }
                if (!$this->isText($typeCell->getDataType())) {
                    $held[] = ['row' => $row, 'reason' => 'Type must be literal text'];
                    continue;
                }
                if (strcasecmp(trim((string) $typeCell->getValue()), 'Service') !== 0) {
                    continue;
                }
            } elseif ($sheet->getCell([$columns['Account'], $row])->getValue() === null
                && $sheet->getCell([$columns['Service'], $row])->getValue() === null) {
                continue;
            }
            $values = [];
            $issues = [];
            foreach (['Account', 'Service'] as $name) {
                $cell = $sheet->getCell([$columns[$name], $row]);
                $type = $cell->getDataType();
                $value = $cell->getValue();
                if ($type === DataType::TYPE_NUMERIC) {
                    $mask = $cell->getStyle()->getNumberFormat()->getFormatCode();
                    $issues[] = $name . (preg_match('/^0{2,}$/D', $mask) ? ' is numeric with a zero-padding mask' : ' is numeric');
                } elseif (!$this->isText($type) || !ctype_digit((string) $value)) {
                    $issues[] = $name . ' requires literal digit text';
                } else {
                    $values[] = (string) $value;
                }
            }
            if (!$issues) {
                $key = implode('/', $values);
                if (array_key_exists($key, $source)) {
                    $source[$key] = true;
                    ++$exact;
                    continue;
                }
                $issues[] = 'account and service pair is absent from reference';
            }
            $held[] = ['row' => $row, 'reason' => implode(', ', $issues)];
        }
        return ['reference_pairs' => count($source), 'exact_rows' => $exact, 'unconfirmed_pairs' => count(array_filter($source, static fn (bool $seen): bool => !$seen)), 'held_rows' => $held];
    }
}
