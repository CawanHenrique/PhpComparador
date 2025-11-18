<?php
ini_set('display_errors', 1);
ini_set('display_startup_errors', 1);
error_reporting(E_ALL);

require 'vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

// Aumentar memória e tempo de execução para arquivos grandes (50k linhas)
ini_set('memory_limit', '-1');
set_time_limit(30000);


$mensagem = "";
$arquivosGerados = [];

// --- FUNÇÕES AUXILIARES ---

function limparCpf($valor) {
    // Remove tudo que não for número
    return preg_replace('/[^0-9]/', '', (string)$valor);
}

function lerPlanilha($caminhoArquivo) {
    $dadosProcessados = [];
    
    // Identifica o tipo de arquivo e carrega
    $spreadsheet = IOFactory::load($caminhoArquivo);
    $sheet = $spreadsheet->getActiveSheet();
    $rows = $sheet->toArray();

    // Pega o cabeçalho (primeira linha) para achar as colunas
    $header = array_map('strtolower', $rows[0]); // Converte para minúsculo
    
    // Descobre o índice das colunas
    $colCpf = array_search('cpfcnpj', $header);
    $colNome = array_search('nome_devedor', $header);

    if ($colCpf === false || $colNome === false) {
        throw new Exception("Colunas 'cpfcnpj' ou 'nome_devedor' não encontradas no arquivo.");
    }

    // Remove o cabeçalho e itera
    unset($rows[0]);

    foreach ($rows as $row) {
        $cpfLimpo = limparCpf($row[$colCpf]);
        
        // Só adiciona se tiver CPF
        if (!empty($cpfLimpo)) {
            // Usamos o CPF como CHAVE do array para comparação rápida
            $dadosProcessados[$cpfLimpo] = [
                'nome_devedor' => $row[$colNome],
                'cpfcnpj' => $cpfLimpo // Salvamos já limpo
            ];
        }
    }
    return $dadosProcessados;
}

function gerarExcel($dados, $nomeArquivo) {
    $spreadsheet = new Spreadsheet();
    $sheet = $spreadsheet->getActiveSheet();

    // Cabeçalho
    $sheet->setCellValue('A1', 'nome_devedor');
    $sheet->setCellValue('B1', 'cpfcnpj');

    $linha = 2;
    foreach ($dados as $item) {
        $sheet->setCellValue('A' . $linha, $item['nome_devedor']);
        $sheet->setCellValueExplicit('B' . $linha, $item['cpfcnpj'], \PhpOffice\PhpSpreadsheet\Cell\DataType::TYPE_STRING);
        $linha++;
    }

    $writer = new Xlsx($spreadsheet);
    $writer->save($nomeArquivo);
    return $nomeArquivo;
}

if ($_SERVER['REQUEST_METHOD'] == 'POST' && isset($_FILES['arquivo_antigo']) && isset($_FILES['arquivo_novo'])) {
    try {
        $antigos = lerPlanilha($_FILES['arquivo_antigo']['tmp_name']);
        $novos = lerPlanilha($_FILES['arquivo_novo']['tmp_name']);

        $novosEntrantes = array_diff_key($novos, $antigos);
        $removidos = array_diff_key($antigos, $novos);

        if (!is_dir('downloads')) mkdir('downloads'); 

        $fileNovos = 'downloads/clientes_novos_' . time() . '.xlsx';
        $fileRemovidos = 'downloads/clientes_removidos_' . time() . '.xlsx';

        gerarExcel($novosEntrantes, $fileNovos);
        gerarExcel($removidos, $fileRemovidos);

        $mensagem = "Processamento concluído com sucesso!";
        $arquivosGerados = [
            'novos' => ['path' => $fileNovos, 'count' => count($novosEntrantes)],
            'removidos' => ['path' => $fileRemovidos, 'count' => count($removidos)]
        ];

    } catch (Exception $e) {
        $mensagem = "Erro: " . $e->getMessage();
    }
}
?>

<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <title>Comparador QuiteAgora (PHP)</title>
    <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-gray-100 p-10">

    <div class="max-w-2xl mx-auto bg-white p-8 rounded-lg shadow-md">
        <h1 class="text-2xl font-bold mb-6 text-blue-600">📊 Comparador de Listas (PHP)</h1>

        <?php if ($mensagem): ?>
            <div class="mb-4 p-4 rounded <?= strpos($mensagem, 'Erro') !== false ? 'bg-red-100 text-red-700' : 'bg-green-100 text-green-700' ?>">
                <?= $mensagem ?>
            </div>
        <?php endif; ?>

        <?php if (!empty($arquivosGerados)): ?>
            <div class="grid grid-cols-2 gap-4 mb-6">
                <div class="p-4 bg-green-50 border border-green-200 rounded">
                    <h3 class="font-bold text-green-800">🆕 Novos Entrantes</h3>
                    <p class="text-sm text-gray-600 mb-2">Qtd: <?= $arquivosGerados['novos']['count'] ?></p>
                    <a href="<?= $arquivosGerados['novos']['path'] ?>" class="inline-block bg-green-600 text-white px-4 py-2 rounded hover:bg-green-700">Baixar Planilha</a>
                </div>
            </div>
            <hr class="my-6">
        <?php endif; ?>

        <form method="POST" enctype="multipart/form-data" class="space-y-6">
            <div>
                <label class="block text-gray-700 font-bold mb-2">1. Planilha Antiga (Referência)</label>
                <input type="file" name="arquivo_antigo" required accept=".xlsx, .xls" class="w-full p-2 border rounded">
            </div>

            <div>
                <label class="block text-gray-700 font-bold mb-2">2. Planilha Nova (Atual)</label>
                <input type="file" name="arquivo_novo" required accept=".xlsx, .xls" class="w-full p-2 border rounded">
            </div>

            <button type="submit" class="w-full bg-blue-600 text-white font-bold py-3 rounded hover:bg-blue-700 transition">
                🚀 PROCESSAR DADOS
            </button>
        </form>
        
        <div class="mt-4 text-xs text-gray-500 text-center">
            Desenvolvido para QuiteAgora
        </div>
    </div>

</body>
</html>