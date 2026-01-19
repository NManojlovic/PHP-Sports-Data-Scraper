<?php

require_once("vendor/autoload.php");
require_once 'simple_html_dom.php';

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

$opts = ['http' => ['header' => 'User-Agent: Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36']];
$context = stream_context_create($opts);

$spreadsheet = new Spreadsheet();
$sheet = $spreadsheet->getActiveSheet();

$sheet->setCellValue('A1', 'Home Team');
$sheet->setCellValue('B1', 'Away Team');
$sheet->setCellValue('C1', 'Score');

$sheet->getStyle("A1:C1")->getFont()->setBold(true);
$sheet->getStyle("A1")->getFont()->getColor()->setRGB('008000'); 
$sheet->getStyle("B1")->getFont()->getColor()->setRGB('F08080'); 
$sheet->getStyle("C1")->getFont()->getColor()->setRGB('FFA500'); 

$html = file_get_html("match_data.html", false, $context);

$scoreIndex = 0;
$row = 2;

for($i = 0; $i < 16; $i += 2){
    
    $homeTeam = $html->find(".js_div_particName", $i)->plaintext;
    $awayTeam = $html->find(".js_div_particName", $i+1)->plaintext;
    $score    = $html->find(".jsScoreDiv", $scoreIndex)->plaintext;
  
    $sheet->setCellValueByColumnAndRow(1, $row, $homeTeam);
    $sheet->setCellValueByColumnAndRow(2, $row, $awayTeam);
    $sheet->setCellValueByColumnAndRow(3, $row, $score);
    
    $scoreIndex++;
    $row++;
}

$writer = new Xlsx($spreadsheet);
$writer->save('Match_Results.xlsx');

?>