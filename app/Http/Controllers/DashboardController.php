<?php

namespace App\Http\Controllers;

use App\Models\Medicine;
use App\Models\Transaction;
use App\Services\InventoryService;
use Illuminate\Http\Request;
use Inertia\Inertia;
use Carbon\Carbon;

class DashboardController extends Controller
{
    public function index(Request $request, InventoryService $inventory)
    {
        $filterType = $request->input('filter_type', 'monthly');
        $filterValue = $request->input('filter_value');
        $searchLog = $request->input('search_log'); // Input pencarian baru

        if (!$filterValue) {
            $filterValue = $filterType === 'monthly' ? Carbon::now()->format('Y-m') : Carbon::now()->format('Y');
        }

        $activeBatches = Transaction::with('medicine')->where('type', 'in')->where('stock_remain', '>', 0)->get()->map(function ($batch) {
            return [
                'id' => $batch->id, 
                'medicine_name' => $batch->medicine->name ?? 'N/A',
                'stock_remain' => $batch->stock_remain, 
                'expired_date' => $batch->expired_date,
            ];
        });

        $lowStockMedicines = Medicine::whereColumn('stock', '<', 'minimum_stock')->get();

        // FITUR BARU: Ambil Log Stok Masuk (Bisa Dicari) untuk mempermudah retur vendor
        $stockInLogsQuery = Transaction::with('medicine')->where('type', 'in');
        
        if ($searchLog) {
            $stockInLogsQuery->where(function($q) use ($searchLog) {
                $q->whereHas('medicine', function($query) use ($searchLog) {
                    $query->where('name', 'like', "%{$searchLog}%");
                })
                ->orWhere('transaction_date', 'like', "%{$searchLog}%");
            });
        }

        $stockInLogs = $stockInLogsQuery->orderBy('created_at', 'desc')->get()->map(function ($tx) {
            return [
                'id' => $tx->id,
                'medicine_name' => $tx->medicine->name ?? 'Obat Dihapus',
                'quantity' => $tx->quantity,
                'stock_remain' => $tx->stock_remain,
                'transaction_date' => $tx->transaction_date,
                'expired_date' => $tx->expired_date ? Carbon::parse($tx->expired_date)->format('d-m-Y') : '-',
                'time' => $tx->created_at ? $tx->created_at->timezone('Asia/Jakarta')->format('H:i:s') : '00:00:00',
            ];
        });

        return Inertia::render('Dashboard/Index', [
            'auth' => ['user' => auth()->user()],
            'financials' => $inventory->getProfitLoss($filterType, $filterValue),
            'activeBatches' => $activeBatches,
            'allMedicines' => Medicine::orderBy('name', 'asc')->get(),
            'lowStockMedicines' => $lowStockMedicines,
            'stockInLogs' => $stockInLogs, // Dikirim ke frontend
            'filters' => [
                'filter_type' => $filterType, 
                'filter_value' => $filterValue,
                'search_log' => $searchLog
            ]
        ]);
    }

    public function exportCsv(Request $request)
    {
        if (auth()->user()->role !== 'owner') abort(403, 'Unauthorized');

        $filterType = $request->query('filter_type', 'monthly');
        $filterValue = $request->query('filter_value');

        $query = Transaction::with('medicine')->where('type', 'out');
        $period = 'monthly';

        if ($filterType === 'yearly' && $filterValue) {
            $query->whereYear('transaction_date', $filterValue);
            $titlePeriode = "LAPORAN STATISTIK PER BULAN - " . $filterValue;
            $statistikHeader = "Bulan";
            $period = 'yearly';
        } else {
            if ($filterValue && count(explode('-', $filterValue)) === 2) {
                $parts = explode('-', $filterValue);
                $query->whereYear('transaction_date', $parts[0])->whereMonth('transaction_date', $parts[1]);
                $dateObj = Carbon::createFromDate($parts[0], $parts[1], 1);
            } else {
                $query->whereMonth('transaction_date', Carbon::now('Asia/Jakarta')->month)->whereYear('transaction_date', Carbon::now('Asia/Jakarta')->year);
                $dateObj = Carbon::now('Asia/Jakarta');
            }
            $titlePeriode = "LAPORAN STATISTIK HARIAN - " . $dateObj->translatedFormat('F Y');
            $statistikHeader = "Tanggal";
        }

        $transactions = $query->get();

        $chartData = [];
        if ($period === 'yearly') {
            $grouped = $transactions->groupBy(function($tx) {
                return Carbon::parse($tx->transaction_date)->format('M');
            });
            $months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
            foreach ($months as $m) {
                $monthTxs = $grouped->get($m, collect([]));
                $chartData[] = [
                    'name' => $m,
                    'Pendapatan' => $monthTxs->sum('revenue'),
                    'Modal' => $monthTxs->sum('capital'),
                    'Laba' => $monthTxs->sum('revenue') - $monthTxs->sum('capital'),
                ];
            }
        } else {
            $grouped = $transactions->groupBy(function($tx) {
                return Carbon::parse($tx->transaction_date)->format('d');
            });
            $dateObjChart = $filterValue ? Carbon::parse($filterValue . '-01') : Carbon::now('Asia/Jakarta');
            $daysInMonth = $dateObjChart->daysInMonth;
            
            for ($i = 1; $i <= $daysInMonth; $i++) {
                $dayStr = str_pad($i, 2, '0', STR_PAD_LEFT);
                $dayTxs = $grouped->get($dayStr, collect([]));
                $chartData[] = [
                    'name' => $i . ' ' . $dateObjChart->format('M'),
                    'Pendapatan' => $dayTxs->sum('revenue'),
                    'Modal' => $dayTxs->sum('capital'),
                    'Laba' => $dayTxs->sum('revenue') - $dayTxs->sum('capital'),
                ];
            }
        }

        $txForTable = $transactions->sortBy(function($tx) {
            return $tx->medicine->name ?? 'Z';
        });
        $medicineTotals = $txForTable->groupBy('medicine_id')->map(function($group) {
            return $group->sum('quantity');
        });

        $filename = "Laporan_Apotek_" . ($filterValue ?? 'Rekap') . ".xls";
        
        header('Content-Type: application/vnd.ms-excel');
        header('Content-Disposition: attachment; filename="' . $filename . '"');
        header('Cache-Control: max-age=0');

        echo '<?xml version="1.0" encoding="utf-8"?>' . "\n";
        echo '<?mso-application progid="Excel.Sheet"?>' . "\n";
        echo '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:html="http://www.w3.org/TR/REC-html40">' . "\n";
        
        echo ' <Styles>' . "\n";
        echo '  <Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="TitleStyle"><Font ss:FontName="Arial" ss:Size="13" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#0F766E" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="HeaderStyle"><Font ss:FontName="Arial" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#0D9488" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="HeaderBlueStyle"><Font ss:FontName="Arial" ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#2563EB" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="SubHeaderStyle"><Font ss:FontName="Arial" ss:Bold="1" ss:Color="#0F766E"/><Interior ss:Color="#F0FDFA" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="BoldText"><Font ss:FontName="Arial" ss:Bold="1"/></Style>' . "\n";
        echo '  <Style ss:ID="BoldLaba"><Font ss:FontName="Arial" ss:Bold="1" ss:Color="#166534"/><Interior ss:Color="#DCFCE7" ss:Pattern="Solid"/></Style>' . "\n";
        echo '  <Style ss:ID="CenterText"><Alignment ss:Horizontal="Center" ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="RightText"><Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>' . "\n";
        echo '  <Style ss:ID="FooterStyle"><Font ss:FontName="Arial" ss:Bold="1"/><Interior ss:Color="#F1F5F9" ss:Pattern="Solid"/><Alignment ss:Vertical="Center"/></Style>' . "\n";
        echo ' </Styles>' . "\n";

        echo ' <Worksheet ss:Name="Rincian Transaksi">' . "\n";
        echo '  <Table>' . "\n";
        for($i=0; $i<9; $i++) echo '   <Column ss:Width="120"/>' . "\n";
        echo '   <Row ss:Height="25"><Cell ss:MergeAcross="8" ss:StyleID="TitleStyle"><Data ss:Type="String">RINCIAN DATA TRANSAKSI PENJUALAN OBAT</Data></Cell></Row>' . "\n";
        echo '   <Row ss:Height="20"><Cell ss:MergeAcross="8" ss:StyleID="SubHeaderStyle"><Data ss:Type="String">Filter Rekap → ' . $titlePeriode . '</Data></Cell></Row>' . "\n";
        echo '   <Row ss:Height="22">' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Nama Obat</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Tanggal Keluar</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Jam Transaksi</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Sisa Stok Gudang</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Qty Keluar (Tx)</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Total Terjual (Periode Ini)</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Pendapatan (Rp)</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Modal HPP (Rp)</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderStyle"><Data ss:Type="String">Laba Bersih (Rp)</Data></Cell>' . "\n";
        echo '   </Row>' . "\n";
        
        $totalPendapatan = 0; $totalModal = 0; $totalLaba = 0;
        foreach ($txForTable as $t) {
            $laba = $t->revenue - $t->capital;
            $totalPendapatan += $t->revenue; $totalModal += $t->capital; $totalLaba += $laba;
            $jamTx = $t->created_at ? $t->created_at->timezone('Asia/Jakarta')->format('H:i:s') : '00:00:00';
            echo '   <Row>' . "\n";
            echo '    <Cell ss:StyleID="BoldText"><Data ss:Type="String">' . ($t->medicine->name ?? 'Obat Dihapus') . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="CenterText"><Data ss:Type="String">' . $t->transaction_date . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="CenterText"><Data ss:Type="String">' . $jamTx . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="CenterText"><Data ss:Type="Number">' . ($t->medicine->stock ?? 0) . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="CenterText"><Data ss:Type="Number">' . $t->quantity . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="CenterText"><Data ss:Type="Number">' . ($medicineTotals[$t->medicine_id] ?? 0) . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="RightText"><Data ss:Type="Number">' . $t->revenue . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="RightText"><Data ss:Type="Number">' . $t->capital . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="RightText"><Data ss:Type="Number">' . $laba . '</Data></Cell>' . "\n";
            echo '   </Row>' . "\n";
        }
        echo '   <Row ss:Height="22">' . "\n";
        echo '    <Cell ss:MergeAcross="5" ss:StyleID="FooterStyle"><Data ss:Type="String">REKAP TOTAL KESELURUHAN:</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="FooterStyle"><Data ss:Type="Number">' . $totalPendapatan . '</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="FooterStyle"><Data ss:Type="Number">' . $totalModal . '</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="FooterStyle"><Data ss:Type="Number">' . $totalLaba . '</Data></Cell>' . "\n";
        echo '   </Row>' . "\n";
        echo '  </Table>' . "\n";
        echo ' </Worksheet>' . "\n";

        echo ' <Worksheet ss:Name="Laporan Statistik">' . "\n";
        echo '  <Table>' . "\n";
        for($i=0; $i<4; $i++) echo '   <Column ss:Width="140"/>' . "\n";
        echo '   <Row ss:Height="25"><Cell ss:MergeAcross="3" ss:StyleID="TitleStyle"><Data ss:Type="String">REKAP GRAFIK</Data></Cell></Row>' . "\n";
        echo '   <Row ss:Height="20">' . "\n";
        echo '    <Cell ss:StyleID="HeaderBlueStyle"><Data ss:Type="String">' . $statistikHeader . '</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderBlueStyle"><Data ss:Type="String">Pendapatan (Rp)</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderBlueStyle"><Data ss:Type="String">Modal HPP (Rp)</Data></Cell>' . "\n";
        echo '    <Cell ss:StyleID="HeaderBlueStyle"><Data ss:Type="String">Laba Bersih (Rp)</Data></Cell>' . "\n";
        echo '   </Row>' . "\n";
        foreach ($chartData as $data) {
            echo '   <Row>' . "\n";
            echo '    <Cell ss:StyleID="CenterText"><Data ss:Type="String">' . $data['name'] . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="RightText"><Data ss:Type="Number">' . $data['Pendapatan'] . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="RightText"><Data ss:Type="Number">' . $data['Modal'] . '</Data></Cell>' . "\n";
            echo '    <Cell ss:StyleID="BoldLaba"><Data ss:Type="Number">' . $data['Laba'] . '</Data></Cell>' . "\n";
            echo '   </Row>' . "\n";
        }
        echo '  </Table>' . "\n";
        echo ' </Worksheet>' . "\n";
        echo '</Workbook>' . "\n";
        exit;
    }
}