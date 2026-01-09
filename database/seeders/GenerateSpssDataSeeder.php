<?php

namespace Database\Seeders;

use Illuminate\Database\Console\Seeds\WithoutModelEvents;
use Illuminate\Database\Seeder;
use Illuminate\Support\Str;
use App\Exports\QuestionnaireFormResponseData;
use Faker\Factory as Faker;

class GenerateSpssDataSeeder extends Seeder
{
    /**
     * Run the database seeds.
     *
     * @return void
     */
    public function run()
    {
        $this->command->info('Starting SPSS Data Generation into Excel...');

        $gender = [
            "Male",
            "Female",
            "Prefer not to say"
        ];

        $age = [
            "0-10",
            "11-20",
            "21-30",
            "31-40",
            "41-50"
        ];

        $job_role = [
            'it/cybersecurity',
            'operations/admin',
            'management',
        ];

        $years_of_experience = [
            "1-2",
            "3-5",
            "6-8",
            "9+"
        ]; 

        $location_of_firm = [
            "Lagos",
            "Abuja",
            "Port Harcourt"
        ]; 

        $firm_size = [
            "1-100",
            "101-200",
            "201-300",
            "301-400"
        ];

        $platform_type = [
            "hybrid",
            "direct-to-consumer",
            "marketplace",
            "others"
        ];

        $niche = [
            "information technology",
            "it delivery",
            "it support",
            "services",
            "fashion",
            "electronic",
            "groceries",
            "oil & gas",
            "engineering and sales",
            "hair brand"
        ];

        $phishing_attempts = [
            "0-10",
            "11-20",
            "21-30",
            "31-40",
            "41-50",
            "51-60"
        ]; 

        $malware_detections = [
            "0-10",
            "11-20",
            "21-30",
            "31-40",
            "41-50",
            "51-60"
        ];

        $confirmed_data_breach = [
            "0-10",
            "11-20",
            "21-30",
            "31-40",
            "41-50",
            "51-60"
        ];

        $platform_fraud_detected = [
            "0-10",
            "11-20",
            "21-30",
            "31-40",
            "41-50",
            "51-60"
        ];

        $checkout_fraud_incident = [
            "0-10",
            "11-20",
            "21-30",
            "31-40",
            "41-50",
            "51-60"
        ];

        $eaopcr = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $skhtorsa = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $wrrcu = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $ppataloay = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $wcpsealtay = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $wawcf = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $sgicdad = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $pndpr = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $isacaor = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $paacsae = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $bpatartad = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $siem_edr = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $whnfirp = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $tpriaaoa = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $ihrcstitlm = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $tcspair = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $cstiufmr = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $masosti = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $sdfdo = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $wrqfci = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $pamedtscp = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $atdfceitlm = [
            "0-6hrs",
            "7-13hrs",
            "14-20hrs",
            "21-27hrs"
        ];
        
        $ctoptptd = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $ssphir = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $caswdr = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $nosrcclitlm = [
            "0",
            "1-5",
            "6-10",
            "11-15",
            "16-20"
        ];

        $cihrorg = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $srchiopm = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $whifldtct = [
            "Strongly Agree ",
            "Agree",
            "Neutral",
            "Disagree",
            "Strongly Disagree",
            "None"
        ];

        $iicchprrtp = [
            "Strongly Disagree",
            "Disagree",
            "Neutral",
            "Agree",
            "Strongly Agree",
            "None"
        ];

        $edcllm = [
            "₦0",
            "₦1-₦4.9",
            "₦5-₦9.9",
            "₦10-₦49.9",
            "₦50-₦100"
        ];

        $total_records = 100;

        for($i = 0; $i < $total_records; $i++){

        }

        $this->command->info('Running SPSS Generate Data into Excel ');

        $this->command->info('Process completed');
    }
}
