<?php

namespace App\Exports;

use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithMapping;

class QuestionnaireFormResponseExport implements FromArray, WithHeadings, WithMapping
{
    protected array $rows;

    public function __construct(array $rows)
    {
        $this->rows = $rows;
    }

    public function headings(): array
    {
        return [
            "gender",
            "age",
            "job_role",
            "years_of_experience",
            "location_of_firm",
            "firm_size",
            "platform_type",
            "niche",
            "phishing_attempts",
            "malware_detections",
            "eaopcr",
            "skhtorsa",
            "wrrcu",
            "ppataloay",
            "wcpsealtay",
            "wawcf",
            "sgicdad",
            "pndpr",
            "isacaor",
            "paacsae",
            "bpatartad",
            "siem_edr",
            "whnfirp",
            "tpriaaoa",
            "ihrcstitlm",
            "tcspair",
            "cstiufmr",
            "masosti",
            "sdfdo",
            "wrqfci",
            "pamedtscp",
            "atdfceitlm",
            "ctoptptd",
            "ssphir",
            "caswdr",
            "nosrcclitlm",
            "cihrorg",
            "srchiopm",
            "whifldtct",
            "iicchprrtp",
            "edcllm",
        ];
    }

    public function array(): array
    {
        return $this->rows;
    }

    public function map($row): array
    {
        return [
            $row['gender'],
            $row['age'],
            $row['job_role'],
            $row['years_of_experience'],
            $row['location_of_firm'],
            $row['firm_size'],
            $row['platform_type'],
            $row['niche'],
            $row['phishing_attempts'],
            $row['malware_detections'],
            $row['eaopcr'],
            $row['skhtorsa'],
            $row['wrrcu'],
            $row['ppataloay'],
            $row['wcpsealtay'],
            $row['wawcf'],
            $row['sgicdad'],
            $row['pndpr'],
            $row['isacaor'],
            $row['paacsae'],
            $row['bpatartad'],
            $row['siem_edr'],
            $row['whnfirp'],
            $row['tpriaaoa'],
            $row['ihrcstitlm'],
            $row['tcspair'],
            $row['cstiufmr'],
            $row['masosti'],
            $row['sdfdo'],
            $row['wrqfci'],
            $row['pamedtscp'],
            $row['atdfceitlm'],
            $row['ctoptptd'],
            $row['ssphir'],
            $row['caswdr'],
            $row['nosrcclitlm'],
            $row['cihrorg'],
            $row['srchiopm'],
            $row['whifldtct'],
            $row['iicchprrtp'],
            $row['edcllm'],
        ];
    }
}
