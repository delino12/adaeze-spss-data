<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;
use Illuminate\Support\Str;
use App\Exports\QuestionnaireFormResponseExport;
use Maatwebsite\Excel\Facades\Excel;

class ExportController extends Controller
{
    /**
    *
    * Export Records
    * @param
    *
    */
    public function index(Request $request){
        $data = [];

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

        $total_records = 300;

        for($i = 0; $i < $total_records; $i++){
            
            $data[] = [
                "gender"        => $gender[array_rand($gender)],
                "age"           => $age[array_rand($age)],
                "job_role"      => $job_role[array_rand($job_role)],
                "years_of_experience" => $years_of_experience[array_rand($years_of_experience)],
                "location_of_firm" => $location_of_firm[array_rand($location_of_firm)],
                "firm_size"     => $firm_size[array_rand($firm_size)],
                "platform_type" => $platform_type[array_rand($platform_type)],
                "niche"         => $niche[array_rand($niche)],
                "phishing_attempts" => $phishing_attempts[array_rand($phishing_attempts)],
                "malware_detections" => $malware_detections[array_rand($malware_detections)],
                "eaopcr"        => $eaopcr[array_rand($eaopcr)],
                "skhtorsa"      => $skhtorsa[array_rand($skhtorsa)],
                "wrrcu"         => $wrrcu[array_rand($wrrcu)],
                "ppataloay"     => $ppataloay[array_rand($ppataloay)],
                "wcpsealtay"    => $wcpsealtay[array_rand($wcpsealtay)],
                "wawcf"         => $wawcf[array_rand($wawcf)],
                "sgicdad"       => $sgicdad[array_rand($sgicdad)],
                "pndpr"         => $pndpr[array_rand($pndpr)],
                "isacaor"       => $isacaor[array_rand($isacaor)],
                "paacsae"       => $paacsae[array_rand($paacsae)],
                "bpatartad"     => $bpatartad[array_rand($bpatartad)],
                "siem_edr"      => $siem_edr[array_rand($siem_edr)],
                "whnfirp"       => $whnfirp[array_rand($whnfirp)],
                "tpriaaoa"      => $tpriaaoa[array_rand($tpriaaoa)],
                "ihrcstitlm"    => $ihrcstitlm[array_rand($ihrcstitlm)],
                "tcspair"       => $tcspair[array_rand($tcspair)],
                "cstiufmr"      => $cstiufmr[array_rand($cstiufmr)],
                "masosti"       => $masosti[array_rand($masosti)],
                "sdfdo"         => $sdfdo[array_rand($sdfdo)],
                "wrqfci"        => $wrqfci[array_rand($wrqfci)],
                "pamedtscp"     => $pamedtscp[array_rand($pamedtscp)],
                "atdfceitlm"    => $atdfceitlm[array_rand($atdfceitlm)],
                "ctoptptd"      => $ctoptptd[array_rand($ctoptptd)],
                "ssphir"        => $ssphir[array_rand($ssphir)],
                "caswdr"        => $caswdr[array_rand($caswdr)],
                "nosrcclitlm"   => $nosrcclitlm[array_rand($nosrcclitlm)],
                "cihrorg"       => $cihrorg[array_rand($cihrorg)],
                "srchiopm"      => $srchiopm[array_rand($srchiopm)],
                "whifldtct"     => $whifldtct[array_rand($whifldtct)],
                "iicchprrtp"    => $iicchprrtp[array_rand($iicchprrtp)],
                "edcllm"        => $edcllm[array_rand($edcllm)],
            ];

        }

        // body
        return Excel::download(new QuestionnaireFormResponseExport($data), 'spss.xlsx');
    }
}
