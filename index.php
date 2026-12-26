<?php
/**
 * Excel_Multi-Sheet_Search（品番コード → プライス品番・タグ品番）
 * ============================================================
 * Docker での使い方（推奨）
 *   docker-compose.yml で Excelフォルダを /Work、索引用フォルダを /Index に
 *   渡してください（docker-compose.yml の例を同梱）。
 *     volumes:
 *       - /path/to/Excelフォルダ:/Work:ro
 *       - ./index:/Index
 *   ブラウザで開いて 品番コード（8桁、例: 12345678）を入れて検索します。
 *
 * 設定（画面下部の「設定」から変更でき、/Index/settings.json に保存されます）
 *   - 検索フォルダ：初期値は /Work（Dockerで渡したフォルダ）。日本語フォルダ可
 *   - 読み込むシート：何枚目か（初期値＝1枚目）／シート名の一部／全シート
 *     ※シート名はファイルごとに変わる前提で、既定は「1枚目」です
 *   - 検索列：検索対象の列を A〜Z で指定（例: N ／ A-Z ／ B,N,P）
 *     空欄＝見出し行から「メーカー品番(品番コード)」列を自動判定
 *     セル内に「12345678+12345679」のように複数品番が入っている場合も、
 *     数字の塊ごとに切り分けて照合するので、どちらでもヒットします
 *   - 表示列：結果に表示する列を A〜Z で指定（最大10個）
 *     空欄＝標準表示（プライス品番／品番コード／商品名／売価など）
 *   - 結合セル：結合範囲は左上の値を全体に展開してから検索・表示します
 *     （横結合の見出し、縦結合で複数行にまたがる値も拾います）
 *
 * 索引（インデックス）
 *   /Index/search_index_v2.json に索引を保持し、2回目以降は高速です。
 *   Excelの追加・更新・削除は変更分だけ自動で読み直します。
 *   シート設定を変えた場合は索引を作り直します（自動）。
 *
 * その他
 *   - 日本語フォルダ名・日本語ファイル名対応（UTF-8）
 *   - 外部ライブラリ不要（ZipArchive+DOM、zip拡張が無いPHPでは内蔵リーダー）
 *   - 旧形式 .xls は対象外（.xlsx で保存し直してください）
 *   - Dockerを使わない場合は、このファイルをExcelフォルダに置けば
 *     そのフォルダが検索対象になり、索引も同じ場所に作られます
 */

error_reporting(E_ALL & ~E_DEPRECATED);
ini_set('display_errors', '0');
if (function_exists('set_time_limit')) { @set_time_limit(180); }
if (function_exists('mb_internal_encoding')) { mb_internal_encoding('UTF-8'); }
// 時刻表示のタイムゾーン（php公式イメージは既定がUTCで9時間ずれるため）。環境変数 TZ で変更可
$APP_TZ = getenv('TZ'); if (!$APP_TZ) $APP_TZ = 'Asia/Tokyo'; @date_default_timezone_set($APP_TZ);

$EXTS = array('xlsx', 'xlsm');

/* ---------------- 保存先（索引・設定）の決定 ---------------- */

function bootstrap_index_dir() {
    $env = getenv('EMS_INDEX_DIR');
    if ($env && is_dir($env) && is_writable($env)) return $env;
    if (is_dir('/Index') && is_writable('/Index')) return '/Index';
    if (is_writable(__DIR__)) return __DIR__;
    return sys_get_temp_dir();
}
$INDEX_DIR = bootstrap_index_dir();
$SETTINGS_FILE = $INDEX_DIR . '/settings.json';
$CACHE_FILE = $INDEX_DIR . '/search_index_v2.json';
$INDEX_MOUNTED = false;
$mountsTxt = @file_get_contents('/proc/mounts');
if ($mountsTxt) $INDEX_MOUNTED = (bool)preg_match('/\s\/Index\s/', $mountsTxt);
$INDEX_FALLBACK = ($INDEX_DIR !== '/Index');
$IDX_WARN = is_dir('/Index') && ($INDEX_FALLBACK || !$INDEX_MOUNTED);
// 以前コンテナ内に保存されていた設定・索引があれば /Index へ自動移行する
if ($INDEX_DIR === '/Index' && __DIR__ !== '/Index') {
    foreach (array('settings.json', 'search_index_v2.json') as $fn) {
        if (!is_file($INDEX_DIR . '/' . $fn) && is_file(__DIR__ . '/' . $fn)) @copy(__DIR__ . '/' . $fn, $INDEX_DIR . '/' . $fn);
    }
}

/* ---------------- 設定 ---------------- */

function default_settings() {
    $base = getenv('EMS_WORK_DIR');
    if (!$base) $base = is_dir('/Work') ? '/Work' : __DIR__;
    return array(
        'base_dir'     => $base,
        'sheet_mode'   => 'index', // index=何枚目 / name=名前の一部 / all=全シート
        'sheet_index'  => 1,
        'sheet_name'   => '',
        'search_cols'  => '',      // 例 "N" "A-Z" "B,N,P"（空欄=見出し自動判定）
        'display_cols' => '',      // 例 "F,N,C,L,O"（最大10、空欄=標準表示）
        'bg_mode'      => 'on',  // on / off / light / black
        'bg_nodes'     => 'mid', // low=44 / mid=88 / high=160
        'layout'       => '',      // 表示レイアウトJSON（空欄=標準表示）
        'image_tpl'    => '',      // 画像URLテンプレート（空欄=画像なし）
        'show_age'     => '0',     // ファイルの時期表示 1=する 0=しない
        'nodes_show'   => '1',     // ノード表示 1=する 0=完全に非表示
        'unc_prefix'   => '',      // 例 \\NAS\共有フォルダ\Excelフォルダ（検索フォルダに対応するWindows側UNCパス）
        'per_page'     => 100,     // 検索結果の1ページ表示件数（これを超えるとページ送りが出る）
    );
}
function load_settings($file) {
    $s = default_settings();
    if (is_file($file)) {
        $j = json_decode((string)@file_get_contents($file), true);
        if (is_array($j)) $s = array_merge($s, $j); // 未知のキーも保持する（版を跨いでも設定が消えないように）
    }
    $s['sheet_index'] = max(1, (int)$s['sheet_index']);
    if (!in_array($s['sheet_mode'], array('index', 'name', 'all'), true)) $s['sheet_mode'] = 'index';
    return $s;
}
$SETTINGS = load_settings($SETTINGS_FILE);

/* 設定の保存・索引リセット（POST） */
if ($_SERVER['REQUEST_METHOD'] === 'POST' && isset($_POST['action'])) {
    if ($_POST['action'] === 'save_settings') {
        $SETTINGS['base_dir'] = trim((string)$_POST['base_dir']);
        $SETTINGS['sheet_mode'] = (string)$_POST['sheet_mode'];
        $SETTINGS['sheet_index'] = max(1, (int)$_POST['sheet_index']);
        $SETTINGS['sheet_name'] = trim((string)$_POST['sheet_name']);
        $SETTINGS['search_cols'] = trim((string)$_POST['search_cols']);
        $SETTINGS['display_cols'] = trim((string)$_POST['display_cols']);
        $SETTINGS['bg_mode'] = (string)($_POST['bg_mode'] ?? 'on');
        $SETTINGS['bg_nodes'] = (string)($_POST['bg_nodes'] ?? 'mid');
        $SETTINGS['layout'] = trim((string)($_POST['layout'] ?? ''));
        $SETTINGS['image_tpl'] = trim((string)($_POST['image_tpl'] ?? ''));
        $SETTINGS['show_age'] = (($_POST['show_age'] ?? '0') === '1') ? '1' : '0';
        $SETTINGS['nodes_show'] = (($_POST['nodes_show'] ?? '1') === '0') ? '0' : '1';
        $SETTINGS['unc_prefix'] = trim((string)($_POST['unc_prefix'] ?? ''));
        $SETTINGS['per_page'] = max(10, min(1000, (int)($_POST['per_page'] ?? 100)));
        if (!in_array($SETTINGS['sheet_mode'], array('index', 'name', 'all'), true)) $SETTINGS['sheet_mode'] = 'index';
        if (!in_array($SETTINGS['bg_mode'], array('on', 'off', 'light', 'black'), true)) $SETTINGS['bg_mode'] = 'on';
        if (!in_array($SETTINGS['bg_nodes'], array('low', 'mid', 'high'), true)) $SETTINGS['bg_nodes'] = 'mid';
        if (is_file($SETTINGS_FILE)) @copy($SETTINGS_FILE, $SETTINGS_FILE . '.bak');
        // 保存できなかったのに「保存しました」と出さないよう、成否を見て遷移先を変える
        $saveOk = atomic_write($SETTINGS_FILE, json_encode($SETTINGS, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT | JSON_INVALID_UTF8_SUBSTITUTE));
    } elseif ($_POST['action'] === 'rebuild') {
        @unlink($CACHE_FILE);
        @unlink($CACHE_FILE . '.partial.json');
    }
    $loc = strtok($_SERVER['REQUEST_URI'], '?') . (empty($saveOk) && isset($_POST['action']) && $_POST['action'] === 'save_settings' ? '?saved=0' : '?saved=1');
    header('Location: ' . $loc);
    exit;
}

$BASE_DIR = $SETTINGS['base_dir'];
$BG_MODE = $SETTINGS['bg_mode'] ?? 'on';
if (!in_array($BG_MODE, array('on', 'off', 'light', 'black'), true)) $BG_MODE = 'on';
$BG_NODES = $SETTINGS['bg_nodes'] ?? 'mid';
if (!in_array($BG_NODES, array('low', 'mid', 'high'), true)) $BG_NODES = 'mid';
$BG_COUNT = array('low' => 44, 'mid' => 88, 'high' => 160)[$BG_NODES];

/* ---------------- 小物関数 ---------------- */

define('APP_VERSION', '2.16');
function h($s) { return htmlspecialchars((string)$s, ENT_QUOTES, 'UTF-8'); }

/** 一時ファイルに書いてから rename で差し替える（書き込み途中の壊れた JSON を別リクエストが読むのを防ぐ）。成功で true */
function atomic_write($file, $data) {
    // json_encode 失敗（false）や空データを「成功（0バイト書き込み）」として扱わない
    if ($data === false || $data === null || $data === '') return false;
    $tmp = $file . '.tmp.' . getmypid();
    $n = @file_put_contents($tmp, $data, LOCK_EX);
    if ($n === false || $n !== strlen($data)) { @unlink($tmp); return false; }
    if (!@rename($tmp, $file)) { @unlink($tmp); return false; }
    return true;
}

/** 全角数字→半角（区切り文字は残す） */
function halfwidth_digits($s) {
    return strtr((string)$s, array(
        '０'=>'0','１'=>'1','２'=>'2','３'=>'3','４'=>'4',
        '５'=>'5','６'=>'6','７'=>'7','８'=>'8','９'=>'9',
    ));
}
/** 数字だけ取り出す */
function digits_only($s) { return preg_replace('/[^0-9]/', '', halfwidth_digits($s)); }

/** 品番コードの照合キー：8桁に左ゼロ埋め（Excel数値だと先頭0が落ちるため） */
function code_key($digits) {
    if ($digits === '') return '';
    if (strlen($digits) <= 8) return str_pad($digits, 8, '0', STR_PAD_LEFT);
    return $digits;
}

/** セル内の数字の塊を全部取り出す（"12345678+12345679" → ["12345678","12345679"]） */
function number_tokens($cell) {
    $t = halfwidth_digits($cell);
    if (!preg_match_all('/[0-9]+/', $t, $m)) return array();
    return $m[0];
}

/** 数値セルの表示整形：12345678.0 → "12345678" */
function fmt_num($v) {
    $v = trim((string)$v);
    if ($v === '') return '';
    if (is_numeric($v)) {
        $f = (float)$v;
        if ($f == floor($f) && abs($f) < 1e15) return (string)(int)$f;
        return rtrim(rtrim($v, '0'), '.');
    }
    return $v;
}
/** 枝番セル用：文字列の先頭0は保持し、数値の「.0」だけ除去する（"001" → "001"、"1.0" → "1"） */
function fmt_branch($v) {
    $v = trim((string)$v);
    if (preg_match('/^(\d+)\.0+$/', $v, $m)) return $m[1];
    return $v;
}
/** プライス品番の照合キー："123-001" → "123#1"（枝番を数値化し、先頭0の有無の違いを吸収する） */
function price_norm_key($s) {
    $t = halfwidth_digits(trim((string)$s));
    if (!preg_match('/^(\d+)-(\d+)$/', $t, $m)) return '';
    return (int)$m[1] . '#' . (int)$m[2];
}
function fmt_money($v) {
    $v = trim((string)$v);
    if ($v === '' || !is_numeric($v)) return $v;
    return number_format((float)$v);
}
function col_to_num($col) {
    $n = 0;
    for ($i = 0; $i < strlen($col); $i++) $n = $n * 26 + (ord($col[$i]) - 64);
    return $n;
}
function num_to_col($n) {
    $s = '';
    while ($n > 0) { $m = ($n - 1) % 26; $s = chr(65 + $m) . $s; $n = (int)(($n - $m - 1) / 26); }
    return $s;
}

/**
 * 列指定文字列を列文字の配列にする。
 * 例: "N" / "A-Z" / "B,N,P" / "Ｆ，Ｎ"（全角・読点も可）
 * $max を超えた分は切り捨て、戻り値の2番目で知らせる。
 */
function parse_cols_spec($spec, $max) {
    $spec = trim((string)$spec);
    if ($spec === '') return array(array(), false);
    if (function_exists('mb_convert_kana')) $spec = mb_convert_kana($spec, 'a');
    $spec = strtoupper(str_replace(array('、', '・', ' ', '　', '/', ';'), ',', $spec));
    $cols = array(); $truncated = false;
    foreach (explode(',', $spec) as $tok) {
        $tok = trim($tok);
        if ($tok === '') continue;
        if (preg_match('/^([A-Z])-([A-Z])$/', $tok, $m)) {
            for ($n = col_to_num($m[1]); $n <= col_to_num($m[2]); $n++) $cols[] = num_to_col($n);
        } elseif (preg_match('/^[A-Z]{1,2}$/', $tok)) {
            $cols[] = $tok;
        }
    }
    $cols = array_values(array_unique($cols));
    if ($max > 0 && count($cols) > $max) { $cols = array_slice($cols, 0, $max); $truncated = true; }
    return array($cols, $truncated);
}

list($SEARCH_COLS, $searchTrunc) = parse_cols_spec($SETTINGS['search_cols'], 0);
list($DISPLAY_COLS, $displayTrunc) = parse_cols_spec($SETTINGS['display_cols'], 10);
$KEY_LABELS = array('price' => 'プライス品番・タグ品番', 'code' => '品番コード', 'name' => '商品名', 'group' => 'グループ', 'sell' => '推定売価', 'base_price' => '基準価格', 'cost' => '推定原価', 'spec' => 'スペック', 'image' => '画像', 'file' => 'Excel名');
/* 表示レイアウト（JSON）: [{"key":"price","label":"..."},{"col":"N","label":"..."}] */
function parse_layout($json) {
    if (trim((string)$json) === '') return null;
    $a = json_decode($json, true);
    if (!is_array($a)) return null;
    $out = array();
    foreach ($a as $e) {
        if (!is_array($e)) continue;
        $key = isset($e['key']) ? (string)$e['key'] : '';
        $col = isset($e['col']) ? strtoupper(trim((string)$e['col'])) : '';
        $label = isset($e['label']) ? (string)$e['label'] : '';
        if (in_array($key, array('price','code','name','group','sell','base_price','cost','spec','image','file'), true)) {
            $out[] = array('key' => $key, 'col' => '', 'label' => $label);
        } elseif (preg_match('/^[A-Z]{1,2}$/', $col)) {
            $out[] = array('key' => '', 'col' => $col, 'label' => $label);
        }
        if (count($out) >= 15) break;
    }
    return $out ? $out : null;
}
function layout_label($e, $displayLabels) {
    global $KEY_LABELS;
    if ($e['label'] !== '') return $e['label'];
    if ($e['key'] !== '') return $KEY_LABELS[$e['key']] ?? $e['key'];
    return $displayLabels[$e['col']] ?? ($e['col'] . '列');
}
function layout_value($r, $e) {
    if ($e['key'] !== '') {
        switch ($e['key']) {
            case 'price': return array($r['fields']['price'], 'price');
            case 'code': return array($r['fields']['code'], '');
            case 'name': return array($r['fields']['name'], '');
            case 'group': return array($r['fields']['group'], '');
            case 'sell': return array(fmt_money($r['fields']['sell']), 'num');
            case 'base_price': return array(fmt_money($r['fields']['base_price']), 'num');
            case 'cost': return array(fmt_money($r['fields']['cost']), 'num');
            case 'spec': return array($r['fields']['spec'], '');
        }
    }
    return array(display_value($r, $e['col']), '');
}
function file_age_label($ts) {
    if (!$ts) return '';
    $d = floor((time() - $ts) / 86400);
    if ($d < 1) return '今日のファイル';
    if ($d < 7) return $d . '日前のファイル';
    if ($d < 30) return '約' . max(1, (int)round($d / 7)) . '週間前のファイル';
    $base = date('Y年n月', $ts) . '頃のファイル';
    if ($d < 365) return $base . '（約' . max(1, (int)round($d / 30.4)) . 'ヶ月前）';
    return $base;
}
function age_div($r) {
    global $BASE_DIR, $AGE_ON;
    if (!$AGE_ON) return '';
    static $cache = array();
    $f = $r['file'];
    if (!array_key_exists($f, $cache)) $cache[$f] = @filemtime($BASE_DIR . '/' . $f);
    $label = file_age_label($cache[$f] ? $cache[$f] : null);
    return $label === '' ? '' : '<div class="loc">' . h($label) . '</div>';
}
function image_url($r, $tpl) {
    $tpl = trim((string)$tpl);
    if ($tpl === '') return '';
    $map = array(
        '{code}'  => rawurlencode($r['fields']['code']),
        '{price}' => rawurlencode($r['fields']['price']),
        '{name}'  => rawurlencode($r['fields']['name']),
        '{group}' => rawurlencode($r['fields']['group'])
    );
    return strtr($tpl, $map);
}
function img_cell($r, $tpl, $removeOnError = false) {
    $u = image_url($r, $tpl);
    if ($u === '') return '';
    $u = h($u);
    // 画像のみ表示では「ありません」に置き換えず、要素ごと消す（説明文「無ければ自動で消えます」と一致させる）
    $onerr = $removeOnError ? 'imgRemove(this)' : 'imgMissing(this)';
    return '<img src="' . $u . '" alt="" loading="lazy" style="max-width:72px;max-height:72px;border-radius:6px;cursor:zoom-in" onclick="openImgPopup(this.src)" onerror="' . $onerr . '">';
}
$IMG_ON = trim((string)($SETTINGS['image_tpl'] ?? '')) !== '';
$AGE_ON = ($SETTINGS['show_age'] ?? '0') === '1';
$NODES_SHOW = ($SETTINGS['nodes_show'] ?? '1') === '1';
$LAYOUT = parse_layout($SETTINGS['layout'] ?? '');
$LAYOUT_EXAMPLE = json_encode(array(
    array('key' => 'price', 'label' => $KEY_LABELS['price']),
    array('key' => 'code', 'label' => $KEY_LABELS['code']),
    array('key' => 'name', 'label' => $KEY_LABELS['name']),
    array('key' => 'group', 'label' => $KEY_LABELS['group']),
    array('key' => 'sell', 'label' => $KEY_LABELS['sell']),
    array('key' => 'base_price', 'label' => $KEY_LABELS['base_price']),
    array('key' => 'cost', 'label' => $KEY_LABELS['cost']),
    array('key' => 'spec', 'label' => $KEY_LABELS['spec']),
    array('key' => 'file', 'label' => $KEY_LABELS['file'])
), JSON_UNESCAPED_UNICODE);
$LAYOUT_EFFECTIVE = $LAYOUT;
if (!$LAYOUT_EFFECTIVE) {
    $LAYOUT_EFFECTIVE = array();
    foreach (array('price','code','name','group','sell','base_price','cost','spec','file') as $k) {
        $LAYOUT_EFFECTIVE[] = array('key' => $k, 'col' => '', 'label' => $KEY_LABELS[$k]);
    }
}


/* ---------------- xlsx 解析（ZipArchive + DOM、zip拡張が無い環境では純PHPリーダー） ---------------- */

/* xlsx 展開の上限（1エントリの非圧縮サイズ／結合セルの展開範囲）。巨大なファイルがあってもメモリを使い切らないため */
define('EMS_MAX_ENTRY_BYTES', 32 * 1024 * 1024);
define('EMS_MAX_MERGE_ROWS', 200);
define('EMS_MAX_MERGE_COLS', 40);

class MiniZip {
    private $data = null; private $entries = array();
    public function __construct($path) {
        $this->data = @file_get_contents($path);
        if ($this->data === false) return;
        $len = strlen($this->data);
        $eocd = -1;
        for ($i = $len - 22; $i >= max(0, $len - 65557); $i--) {
            if (substr($this->data, $i, 4) === "PK\x05\x06") { $eocd = $i; break; }
        }
        if ($eocd < 0) { $this->data = null; return; }
        $cdCount = unpack('v', substr($this->data, $eocd + 10, 2))[1];
        $pos = unpack('V', substr($this->data, $eocd + 16, 4))[1];
        for ($n = 0; $n < $cdCount; $n++) {
            if (substr($this->data, $pos, 4) !== "PK\x01\x02") break;
            $method = unpack('v', substr($this->data, $pos + 10, 2))[1];
            $compSize = unpack('V', substr($this->data, $pos + 20, 4))[1];
            $rawSize = unpack('V', substr($this->data, $pos + 24, 4))[1];
            $nameLen = unpack('v', substr($this->data, $pos + 28, 2))[1];
            $extraLen = unpack('v', substr($this->data, $pos + 30, 2))[1];
            $commentLen = unpack('v', substr($this->data, $pos + 32, 2))[1];
            $localOffset = unpack('V', substr($this->data, $pos + 42, 4))[1];
            $name = substr($this->data, $pos + 46, $nameLen);
            $this->entries[$name] = array($method, $compSize, $localOffset, $rawSize);
            $pos += 46 + $nameLen + $extraLen + $commentLen;
        }
    }
    public function ok() { return $this->data !== null; }
    public function getFromName($name) {
        if ($this->data === null || !isset($this->entries[$name])) return false;
        list($method, $compSize, $offset, $rawSize) = $this->entries[$name];
        if ($rawSize > EMS_MAX_ENTRY_BYTES) return false; // 異常に大きいエントリは展開しない
        if (substr($this->data, $offset, 4) !== "PK\x03\x04") return false;
        $nameLen = unpack('v', substr($this->data, $offset + 26, 2))[1];
        $extraLen = unpack('v', substr($this->data, $offset + 28, 2))[1];
        $raw = substr($this->data, $offset + 30 + $nameLen + $extraLen, $compSize);
        if ($method === 0) return $raw;
        if ($method === 8) { $out = @gzinflate($raw); if ($out === false || strlen($out) > EMS_MAX_ENTRY_BYTES) return false; return $out; }
        return false;
    }
}
class XlsxReader {
    private $zip = null; private $mini = null;
    public function __construct($path) {
        if (class_exists('ZipArchive')) {
            $z = new ZipArchive();
            if ($z->open($path) === true) { $this->zip = $z; return; }
        }
        $m = new MiniZip($path);
        if ($m->ok()) $this->mini = $m;
    }
    public function ok() { return $this->zip !== null || $this->mini !== null; }
    public function getFromName($name) {
        if ($this->zip !== null) {
            $st = $this->zip->statName($name);
            if ($st !== false && isset($st['size']) && $st['size'] > EMS_MAX_ENTRY_BYTES) return false;
            $out = $this->zip->getFromName($name);
            if ($out !== false && strlen($out) > EMS_MAX_ENTRY_BYTES) return false;
            return $out;
        }
        if ($this->mini !== null) return $this->mini->getFromName($name);
        return false;
    }
    public function close() { if ($this->zip !== null) $this->zip->close(); }
}
function load_dom($xml) {
    if ($xml === false || $xml === null || $xml === '') return null;
    $doc = new DOMDocument();
    libxml_use_internal_errors(true);
    $ok = $doc->loadXML($xml);
    libxml_clear_errors();
    return $ok ? $doc : null;
}

/** 文字列要素（<si> / <is>）の本文だけを連結する。ふりがな（<rPh>）内の <t> は含めない（「指輪ユビワ」化の防止） */
function xml_text_no_phonetic($node) {
    $xp = new DOMXPath($node->ownerDocument);
    $ts = $xp->query(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]", $node);
    if ($ts === false) return $node->textContent;
    $s = '';
    foreach ($ts as $t) $s .= $t->textContent;
    return $s;
}

/** 1ファイル分の対象行を取り出す。戻り値: array('rows'=>[...], 'error'=>null|string) */
function parse_xlsx($path, $settings) {
    $zip = new XlsxReader($path);
    if (!$zip->ok()) return array('rows' => array(), 'error' => 'ファイルを開けませんでした');

    $shared = array();
    $ssDoc = load_dom($zip->getFromName('xl/sharedStrings.xml'));
    if ($ssDoc) foreach ($ssDoc->getElementsByTagName('si') as $si) $shared[] = xml_text_no_phonetic($si);

    $wbDoc = load_dom($zip->getFromName('xl/workbook.xml'));
    if (!$wbDoc) { $zip->close(); return array('rows' => array(), 'error' => 'workbook.xml が読めません'); }
    $rels = array();
    $relDoc = load_dom($zip->getFromName('xl/_rels/workbook.xml.rels'));
    if ($relDoc) foreach ($relDoc->getElementsByTagName('Relationship') as $r) {
        $rels[$r->getAttribute('Id')] = $r->getAttribute('Target');
    }
    $sheets = array(); // 並び順 = ワークブックの表示順（1枚目, 2枚目, ...）
    foreach ($wbDoc->getElementsByTagName('sheet') as $sh) {
        $rid = $sh->getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        if ($rid === '') $rid = $sh->getAttribute('r:id');
        if (!isset($rels[$rid])) continue;
        $target = $rels[$rid];
        if ($target[0] !== '/') $target = 'xl/' . preg_replace('#^\./#', '', $target);
        $sheets[] = array($sh->getAttribute('name'), ltrim($target, '/'));
    }

    // 設定に従って対象シートを選ぶ
    $use = array();
    if ($settings['sheet_mode'] === 'all') {
        foreach ($sheets as $i => $s) $use[] = array($s[0], $s[1], $i + 1);
    } elseif ($settings['sheet_mode'] === 'name') {
        foreach ($sheets as $i => $s) if ($settings['sheet_name'] !== '' && strpos($s[0], $settings['sheet_name']) !== false) $use[] = array($s[0], $s[1], $i + 1);
        if (!$use) { $zip->close(); return array('rows' => array(), 'error' => '指定名のシートがありません（名前の一部: ' . $settings['sheet_name'] . '）'); }
    } else { // index: 何枚目（初期値1枚目）
        $idx = $settings['sheet_index'] - 1;
        if (isset($sheets[$idx])) $use[] = array($sheets[$idx][0], $sheets[$idx][1], $idx + 1);
        if (!$use) { $zip->close(); return array('rows' => array(), 'error' => 'シートが ' . $settings['sheet_index'] . ' 枚ありません'); }
    }

    $rows = array();
    foreach ($use as $sheet) {
        list($sheetName, $sheetPath, $sheetNo) = $sheet;
        $doc = load_dom($zip->getFromName($sheetPath));
        if (!$doc) continue;

        /* --- グリッド化（セル値の解決） --- */
        $grid = array(); // 行番号 => 列文字 => 値
        foreach ($doc->getElementsByTagName('row') as $rowEl) {
            $rowNo = (int)$rowEl->getAttribute('r');
            foreach ($rowEl->getElementsByTagName('c') as $c) {
                $ref = $c->getAttribute('r');
                if (!preg_match('/^([A-Z]+)/', $ref, $m)) continue;
                $col = $m[1];
                $t = $c->getAttribute('t');
                $val = '';
                if ($t === 's') {
                    $v = $c->getElementsByTagName('v')->item(0);
                    if ($v !== null && isset($shared[(int)$v->textContent])) $val = $shared[(int)$v->textContent];
                } elseif ($t === 'inlineStr') {
                    $is = $c->getElementsByTagName('is')->item(0);
                    if ($is !== null) $val = xml_text_no_phonetic($is);
                } else {
                    $v = $c->getElementsByTagName('v')->item(0);
                    if ($v !== null) $val = $v->textContent; // 数式セルは計算済みキャッシュ値
                }
                $grid[$rowNo][$col] = trim((string)$val);
            }
        }

        /* --- 結合セルの展開：範囲内の空セルへ左上の値を入れる --- */
        foreach ($doc->getElementsByTagName('mergeCell') as $mc) {
            $ref = $mc->getAttribute('ref');
            if (!preg_match('/^([A-Z]+)([0-9]+)(?::([A-Z]+)([0-9]+))?$/', $ref, $m)) continue;
            $sc = col_to_num($m[1]); $sr = (int)$m[2];
            $ec = isset($m[3]) && $m[3] !== '' ? col_to_num($m[3]) : $sc;
            $er = isset($m[4]) && $m[4] !== '' ? (int)$m[4] : $sr;
            $top = isset($grid[$sr][$m[1]]) ? $grid[$sr][$m[1]] : '';
            if ($top === '') continue;
            // 巨大な結合範囲は展開しない（左上の値だけが残る）
            if (($er - $sr + 1) > EMS_MAX_MERGE_ROWS || ($ec - $sc + 1) > EMS_MAX_MERGE_COLS) continue;
            for ($r = $sr; $r <= $er; $r++) {
                for ($cn = $sc; $cn <= $ec; $cn++) {
                    $colL = num_to_col($cn);
                    if (!isset($grid[$r][$colL]) || $grid[$r][$colL] === '') $grid[$r][$colL] = $top;
                }
            }
        }

        /* --- 見出し判定＋行抽出（列順に走査、見出しキーは先勝ち＝結合見出し対策） --- */
        ksort($grid);
        $map = null; $headers = array();
        foreach ($grid as $rowNo => $cellsRaw) {
            $cells = $cellsRaw;
            uksort($cells, function($a, $b) { return col_to_num($a) - col_to_num($b); });
            $newMap = array(); $newHeaders = array(); $isHeader = false;
            foreach ($cells as $col => $val) {
                $t = preg_replace('/\s+/u', '', $val);
                if ($t === '') continue;
                $newHeaders[$col] = preg_replace('/\s+/u', ' ', $val);
                // 品番列の見出し判定（自社フォーマットに合わせて、このキーワード並びを編集できます）
                if (!isset($newMap['code']) && (strpos($t, '品番コード') !== false || strpos($t, 'メーカー品番') !== false || strpos($t, '商品品番') !== false || strpos($t, '製品品番') !== false || $t === '品番')) { $newMap['code'] = $col; $isHeader = true; }
                if (!isset($newMap['price']) && (strpos($t, 'プライス品番') !== false || strpos($t, 'タグ品番') !== false)) $newMap['price'] = $col;
                if (!isset($newMap['name']) && strpos($t, '商品名') !== false) $newMap['name'] = $col;
                if (!isset($newMap['group']) && strpos($t, 'グループ番号') !== false) $newMap['group'] = $col;
                if (!isset($newMap['qty']) && strpos($t, '発注数') !== false) $newMap['qty'] = $col;
                if (!isset($newMap['base_price']) && strpos($t, '価格') !== false && strpos($t, '売価') === false) $newMap['base_price'] = $col;
                if (!isset($newMap['cost']) && strpos($t, '推定原価') !== false) $newMap['cost'] = $col;
                if (!isset($newMap['sell']) && strpos($t, '売価') !== false) $newMap['sell'] = $col;
                if (!isset($newMap['spec']) && strpos($t, 'スペック') !== false) $newMap['spec'] = $col;
            }
            if ($isHeader) { $map = $newMap; $headers = $newHeaders; continue; }

            // 合計行は除外
            $firstVal = '';
            foreach ($cells as $v) { if ($v !== '') { $firstVal = $v; break; } }
            if ($firstVal === '合計') continue;

            // 中身のある行だけ索引に入れる（空白の雛形行を除外）
            $meaningful = false;
            foreach ($cells as $v) {
                if ($v === '' || $v === '-') continue;
                if (preg_match('/[0-9]{4,}/', halfwidth_digits($v))) { $meaningful = true; break; }
                if (!is_numeric($v) && mb_strlen($v) >= 2) { $meaningful = true; break; }
            }
            if (!$meaningful) continue;

            $get = function($key) use ($map, $cells) {
                if ($map === null || !isset($map[$key])) return '';
                $col = $map[$key];
                return isset($cells[$col]) ? $cells[$col] : '';
            };
            $price = '';
            if ($map !== null && isset($map['price'])) {
                $pn = col_to_num($map['price']);
                $p1 = fmt_num(isset($cells[num_to_col($pn)]) ? $cells[num_to_col($pn)] : '');
                $p2 = isset($cells[num_to_col($pn + 1)]) ? trim($cells[num_to_col($pn + 1)]) : '';
                $p3 = fmt_branch(isset($cells[num_to_col($pn + 2)]) ? $cells[num_to_col($pn + 2)] : '');
                if ($p1 !== '' && preg_match('/^\d+-\d+$/', halfwidth_digits($p1))) {
                    $price = $p1; // 1セルに「612-5857」と完結していれば右隣のセルを巻き込まない
                } elseif ($p1 !== '' && $p3 !== '' && $p3 !== $p1 && preg_match('/^\d+$/', $p3) && ($p2 === '' || $p2 === '-' || $p2 === '－')) {
                    $price = $p1 . '-' . $p3; // 3セル分割（612 / - / 5857）
                } elseif ($p1 !== '' && $p2 !== '' && $p1 !== $p2 && preg_match('/^\d+$/', halfwidth_digits($p2))) {
                    $price = $p1 . $p2; // ハイフンなし2セルは、右が数字のときだけ連結する
                } else $price = $p1;
            }
            $nonEmpty = array();
            foreach ($cells as $col => $v) if ($v !== '') $nonEmpty[$col] = $v;

            $rows[] = array(
                'sheet' => $sheetName,
                'sno' => $sheetNo,
                'row' => $rowNo,
                'cells' => $nonEmpty,
                'headers' => $headers,
                'code_col' => ($map !== null && isset($map['code'])) ? $map['code'] : '',
                'fields' => array(
                    'code' => code_key(digits_only(fmt_num($get('code')))),
                    'price' => $price,
                    'name' => $get('name'),
                    'group' => fmt_num($get('group')),
                    'qty' => fmt_num($get('qty')),
                    'base_price' => fmt_num($get('base_price')),
                    'cost' => fmt_num($get('cost')),
                    'sell' => fmt_num($get('sell')),
                    'spec' => $get('spec'),
                ),
            );
        }
    }
    $zip->close();
    return array('rows' => $rows, 'error' => null);
}

/* ---------------- フォルダ走査＋索引 ---------------- */

function scan_files($base, $exts) {
    $out = array();
    $GLOBALS['SCAN_SKIPPED'] = array();
    $baseReal = realpath($base);
    if ($baseReal === false) return $out;
    try {
        $dirIt = new RecursiveDirectoryIterator($baseReal, FilesystemIterator::SKIP_DOTS);
    } catch (Exception $e) {
        // 読めないフォルダ（権限不足など）では500にせず、警告として返す
        $GLOBALS['SCAN_ERROR'] = '検索フォルダを読み込めませんでした。フォルダの読み取り権限（コンテナの www-data が読めること）を確認してください：' . $base;
        return $out;
    }
    // Synology のシステムフォルダ（ゴミ箱・スナップショット等）と隠しフォルダは走査から外し、
    // 読めないサブフォルダは例外で落とさずスキップして記録する（走査中の例外で検索画面が500になるのを防ぐ）
    $filter = new RecursiveCallbackFilterIterator($dirIt, function ($cur, $key, $it) {
        if ($cur->isDir()) {
            $name = $cur->getFilename();
            if ($name !== '' && $name[0] === '.') return false;
            if (in_array($name, array('#recycle', '@eaDir', '#snapshot'), true)) return false;
            if (!$cur->isReadable()) { $GLOBALS['SCAN_SKIPPED'][] = $cur->getPathname(); return false; }
        }
        return true;
    });
    $it = new RecursiveIteratorIterator($filter, RecursiveIteratorIterator::LEAVES_ONLY, RecursiveIteratorIterator::CATCH_GET_CHILD);
    foreach ($it as $f) {
        if (!$f->isFile()) continue;
        $name = $f->getFilename();
        if ($name[0] === '.' || strpos($name, '~$') === 0) continue;
        $ext = strtolower(pathinfo($name, PATHINFO_EXTENSION));
        if (!in_array($ext, $exts, true)) continue;
        $path = $f->getPathname();
        $rel = ltrim(str_replace('\\', '/', substr($path, strlen($baseReal))), '/');
        $out[$rel] = array('path' => $path, 'mtime' => $f->getMTime(), 'size' => $f->getSize());
    }
    ksort($out);
    return $out;
}

function index_signature($settings) {
    return md5(json_encode(array($settings['base_dir'], $settings['sheet_mode'], $settings['sheet_index'], $settings['sheet_name'], 'fmt5')));
}

function build_index($base, $exts, $settings, $cacheFile) {
    $files = scan_files($base, $exts);
    $sig = index_signature($settings);
    $cache = array(); $cacheSig = null; $fullBuilt = 0; $rebuildSince = 0;
    if (is_file($cacheFile)) {
        $j = json_decode((string)@file_get_contents($cacheFile), true);
        if (is_array($j) && isset($j['files']) && is_array($j['files'])) { $cache = $j['files']; $cacheSig = isset($j['sig']) ? $j['sig'] : null; $fullBuilt = isset($j['full_built']) ? (int)$j['full_built'] : 0; $rebuildSince = isset($j['rebuild_since']) ? (int)$j['rebuild_since'] : 0; }
    }
    // 全再構築の途中経過（partial）が残っていれば作業用キャッシュとして読み込む。
    // 本ファイルは前回の完成版のままなので、再構築の途中でも並行する検索は完成版で当たる
    $partialFile = $cacheFile . '.partial.json';
    if (is_file($partialFile)) {
        $pj = json_decode((string)@file_get_contents($partialFile), true);
        if (is_array($pj) && isset($pj['files']) && is_array($pj['files']) && isset($pj['sig']) && $pj['sig'] === $sig) {
            $cache = $pj['files'];
            if (isset($pj['rebuild_since'])) $rebuildSince = (int)$pj['rebuild_since'];
        } else {
            @unlink($partialFile); // 設定が変わった残骸は捨てる
        }
    }
    $stale = (time() - $fullBuilt >= 3 * 3600); // 前回の全再構築から3時間経っていたら作り直す
    $sigChanged = ($cacheSig !== $sig);
    $full = $sigChanged || $stale;
    // 全再構築は「ラウンド制」にする：開始時刻（rebuild_since）以降に読み直したファイルには pt（解析時刻）が付く。
    // 実行時間制限で途中で終わっても途中経過を保存しておき、次回は残りだけを読み直して完了できる（無限リトライ防止）
    if ($sigChanged) { $cache = array(); $rebuildSince = time(); }
    elseif ($stale && !$rebuildSince) { $rebuildSince = time(); }
    $index = array(); $changed = $full; $errors = array(); $saveFailed = false;
    if (!empty($GLOBALS['SCAN_ERROR'])) $errors['（検索フォルダ）'] = $GLOBALS['SCAN_ERROR'];
    if (!empty($GLOBALS['SCAN_SKIPPED'])) {
        $sk = $GLOBALS['SCAN_SKIPPED'];
        $errors['（読めなかったフォルダ）'] = '読み取り権限が無くスキップしました：' . implode('、', array_slice($sk, 0, 5)) . (count($sk) > 5 ? ' ほか ' . (count($sk) - 5) . ' 件' : '');
    }
    // 途中経過は partial へ書き、本ファイルは完成したときだけ差し替える。
    // full_built（最終の全再構築時刻）は、全再構築が最後まで終わったときだけ進める（差分更新では進めない）
    $flush = function ($interim) use (&$index, &$saveFailed, $cacheFile, $partialFile, $sig, $fullBuilt, $rebuildSince, $full) {
        $payload = array('sig' => $sig, 'full_built' => (!$interim && $full) ? time() : $fullBuilt, 'files' => $index);
        if ($interim && $rebuildSince) $payload['rebuild_since'] = $rebuildSince;
        $enc = json_encode($payload, JSON_UNESCAPED_UNICODE | JSON_INVALID_UTF8_SUBSTITUTE);
        if ($interim) {
            if (!atomic_write($partialFile, $enc)) $saveFailed = true;
        } else {
            if (!atomic_write($cacheFile, $enc)) $saveFailed = true;
            else @unlink($partialFile);
        }
    };
    $parsed = 0; $lastFlush = time();
    foreach ($files as $rel => $info) {
        $c = isset($cache[$rel]) ? $cache[$rel] : null;
        $same = $c && $c['mtime'] === $info['mtime'] && $c['size'] === $info['size'];
        $reusable = $same && (!$full || (isset($c['pt']) && (int)$c['pt'] >= $rebuildSince));
        if ($reusable) {
            $index[$rel] = $c;
        } else {
            $r = parse_xlsx($info['path'], $settings);
            $index[$rel] = array('mtime' => $info['mtime'], 'size' => $info['size'], 'rows' => $r['rows'], 'error' => $r['error'], 'pt' => time());
            $changed = true; $parsed++;
            // 全再構築中は一定件数／一定時間ごとに途中経過を保存する
            if ($full && ($parsed % 15 === 0 || time() - $lastFlush >= 10)) { $flush(true); $lastFlush = time(); }
        }
        if (!empty($index[$rel]['error'])) $errors[$rel] = $index[$rel]['error'];
    }
    if (count($cache) !== count($index)) $changed = true;
    if ($changed) $flush(false); // ここまで到達した＝完成版として本ファイルへ公開する
    if ($saveFailed) $errors['（索引の保存）'] = '索引ファイルを保存できませんでした。索引フォルダの書き込み権限を確認してください（このままだと次回も作り直しになります）。';
    return array('files' => $files, 'index' => $index, 'errors' => $errors, 'rebuilt_full' => $full && !$saveFailed);
}

/* ---------------- ダウンロード（対象フォルダ内のみ許可） ---------------- */

if (isset($_GET['dl'])) {
    $baseReal = realpath($BASE_DIR);
    $target = $baseReal ? realpath($baseReal . '/' . str_replace('\\', '/', (string)$_GET['dl'])) : false;
    $ext = $target ? strtolower(pathinfo($target, PATHINFO_EXTENSION)) : '';
    // 前方一致だけだと /Work の隣の /Work_secret 等も通ってしまうため、区切り（/）まで含めて判定する
    $baseRealSlash = $baseReal ? rtrim($baseReal, '/') . '/' : '';
    if ($target && $baseRealSlash !== '' && strpos($target, $baseRealSlash) === 0 && is_file($target) && in_array($ext, $EXTS, true)) {
        $name = basename($target);
        header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        header('Content-Length: ' . filesize($target));
        header("Content-Disposition: attachment; filename*=UTF-8''" . rawurlencode($name));
        readfile($target);
        exit;
    }
    http_response_code(404);
    exit('ファイルが見つかりません');
}

/* ---------------- 検索 ---------------- */

$q = isset($_GET['q']) ? trim((string)$_GET['q']) : '';
$results = array(); $fileNameHits = array(); $stats = null; $errors = array();
$searched = ($q !== '');

/* ---------------- こだわり絞り込み（期間・系列・金額レンジ。通常検索と日時モードの両方にANDで効く） ---------------- */
$fPreRaw = isset($_GET['fpre']) ? trim((string)$_GET['fpre']) : '';
$fFrom = isset($_GET['ffrom']) ? trim((string)$_GET['ffrom']) : '';
$fTo = isset($_GET['fto']) ? trim((string)$_GET['fto']) : '';
$fAmt = isset($_GET['famt']) ? (string)$_GET['famt'] : 'base_price';
if (!in_array($fAmt, array('base_price', 'sell', 'cost'), true)) $fAmt = 'base_price';
$fMinRaw = isset($_GET['fmin']) ? trim((string)$_GET['fmin']) : '';
$fMaxRaw = isset($_GET['fmax']) ? trim((string)$_GET['fmax']) : '';
$fPreList = array(); // 系列（先頭3桁）＋任意で枝番の頭。スペース／カンマ区切りで複数可
foreach (preg_split('/[\s,、，;；]+/u', halfwidth_digits($fPreRaw)) as $tok) {
    $tok = trim($tok); if ($tok === '') continue;
    if (preg_match('/^(\d+)-(\d*)$/', $tok, $fm)) $fPreList[] = array('series' => (int)$fm[1], 'head' => $fm[2]);
    elseif (preg_match('/^\d+$/', $tok)) $fPreList[] = array('series' => (int)$tok, 'head' => '');
}
$fFromTs = null; $fToTs = null;
if (preg_match('/^\d{4}-\d{2}-\d{2}$/', $fFrom)) { $t = strtotime($fFrom . ' 00:00:00'); if ($t !== false) $fFromTs = $t; }
if (preg_match('/^\d{4}-\d{2}-\d{2}$/', $fTo)) { $t = strtotime($fTo . ' 23:59:59'); if ($t !== false) $fToTs = $t; }
// 金額セルの数値化（カンマ・円記号・空白などを除いて読む。読めなければ null）
function amount_num($v) {
    $t = preg_replace('/[^\d\.\-]/u', '', halfwidth_digits((string)$v));
    if ($t === '' || $t === '-' || $t === '.') return null;
    return floatval($t);
}
$fMin = $fMinRaw !== '' ? amount_num($fMinRaw) : null;
$fMax = $fMaxRaw !== '' ? amount_num($fMaxRaw) : null;
$filtersActive = (!empty($fPreList) || $fFromTs !== null || $fToTs !== null || $fMin !== null || $fMax !== null);
$FILTERS = array('pre' => $fPreList, 'from' => $fFromTs, 'to' => $fToTs, 'amt' => $fAmt, 'min' => $fMin, 'max' => $fMax);
if ($filtersActive) $searched = true; // キーワード空欄でも、絞り込みだけで検索できる
function row_passes_filters($r, $fmtime, $F) {
    if ($F['from'] !== null && $fmtime < $F['from']) return false; // 期間はファイルの更新日時で判定
    if ($F['to'] !== null && $fmtime > $F['to']) return false;
    if (!empty($F['pre'])) {
        $pv = halfwidth_digits(trim((string)$r['fields']['price']));
        if (!preg_match('/^(\d+)-(\d+)$/', $pv, $pm)) return false;
        $okPre = false;
        foreach ($F['pre'] as $fp) {
            if ((int)$pm[1] !== $fp['series']) continue;
            if ($fp['head'] === '') { $okPre = true; break; }
            if (strpos($pm[2], $fp['head']) === 0 || strpos(str_pad($pm[2], 4, '0', STR_PAD_LEFT), $fp['head']) === 0) { $okPre = true; break; }
        }
        if (!$okPre) return false;
    }
    if ($F['min'] !== null || $F['max'] !== null) {
        $v = amount_num(isset($r['fields'][$F['amt']]) ? $r['fields'][$F['amt']] : '');
        if ($v === null) return false; // 金額が読めない行はレンジ指定時には外す
        if ($F['min'] !== null && $v < $F['min']) return false;
        if ($F['max'] !== null && $v > $F['max']) return false;
    }
    return true;
}
$filterDesc = '';
$filterQs = '';
if ($filtersActive) {
    $parts = array();
    if ($fFromTs !== null || $fToTs !== null) $parts[] = '期間 ' . ($fFrom !== '' ? str_replace('-', '/', $fFrom) : '…') . '〜' . ($fTo !== '' ? str_replace('-', '/', $fTo) : '…') . '（ファイル更新日）';
    if (!empty($fPreList)) { $ds = array(); foreach ($fPreList as $fp) $ds[] = $fp['head'] !== '' ? $fp['series'] . '-' . $fp['head'] : (string)$fp['series']; $parts[] = '系列 ' . implode(', ', $ds); }
    if ($fMin !== null || $fMax !== null) { $lbl = array('base_price' => '価格', 'sell' => '売価', 'cost' => '原価'); $parts[] = $lbl[$fAmt] . ' ' . ($fMinRaw !== '' ? $fMinRaw : '…') . '〜' . ($fMaxRaw !== '' ? $fMaxRaw : '…'); }
    $filterDesc = implode(' ・ ', $parts);
    $qs = array();
    if ($fPreRaw !== '') $qs[] = 'fpre=' . rawurlencode($fPreRaw);
    if ($fFrom !== '') $qs[] = 'ffrom=' . rawurlencode($fFrom);
    if ($fTo !== '') $qs[] = 'fto=' . rawurlencode($fTo);
    if ($fMin !== null || $fMax !== null) $qs[] = 'famt=' . $fAmt;
    if ($fMinRaw !== '') $qs[] = 'fmin=' . rawurlencode($fMinRaw);
    if ($fMaxRaw !== '') $qs[] = 'fmax=' . rawurlencode($fMaxRaw);
    $filterQs = $qs ? '&' . implode('&', $qs) : '';
}
$baseOk = is_dir($BASE_DIR) && is_readable($BASE_DIR);
$indexInfo = null;
$rebuiltFull = false;

// 1語分の照合（品番コード完全一致／数字の部分一致／プライス品番／文字列の部分一致）
function row_matches_term($r, $term, $searchCols) {
    // 先頭指定の語（例：614- ／ 614-111）はプライス品番の前方一致として照合する。
    // 「614- 7mm」のように文字の語と組み合わせると、系列＋キーワードのAND検索になる
    $tNorm = str_replace('－', '-', halfwidth_digits($term));
    if (preg_match('/^(\d+)-(\d*)$/', $tNorm, $pm)) {
        $pv = halfwidth_digits(trim((string)$r['fields']['price']));
        if (preg_match('/^(\d+)-(\d+)$/', $pv, $rm)) {
            if ((int)$rm[1] !== (int)$pm[1]) return false; // 系列が違う行はこの語では当たらない
            if ($pm[2] === '') return true; // 系列だけの指定（614-）
            if (strlen($pm[2]) < strlen($rm[2]) && strpos($rm[2], $pm[2]) === 0) return true; // 枝番の途中まで（614-111 → 614-1110）
            if ($pm[2] === $rm[2]) return true; // 完全一致
            // 桁が揃っているのに違う／保存側の枝番が短い（先頭0落ち）場合は、下の price_norm_key 照合へ進む
        }
        // 保存側が「数字-数字」でない行も、品番コードなどの通常照合へ進む
    }
    $qDigits = digits_only($term);
    $qKey = code_key($qDigits);
    $isPriceQuery = (strpos($term, '-') !== false || strpos($term, '－') !== false) && $qDigits !== '';
    $partial = (strlen($qDigits) >= 3 && strlen($qDigits) < 8);
    // 系列だけの数字（例：612）も、プライス品番の系列が一致すれば当てる。
    // 「612 ロゼ」のような系列＋キーワードのAND検索のため（品番コード列の部分一致だけでは系列に当たらなかった）
    if ($partial && $r['fields']['price'] !== '') {
        $pvS = halfwidth_digits(trim((string)$r['fields']['price']));
        if (preg_match('/^(\d+)-(\d+)$/', $pvS, $sm) && (int)$sm[1] === (int)$qDigits) return true;
    }
    // 検索対象列：設定があればその列、無ければ見出し自動判定の品番列（数字）／全列（文字）
    if ($searchCols) {
        $targetCols = $searchCols;
    } elseif ($qDigits !== '') {
        $targetCols = $r['code_col'] !== '' ? array($r['code_col']) : array_keys($r['cells']);
    } else {
        $targetCols = array_keys($r['cells']);
    }
    if ($isPriceQuery && $r['fields']['price'] !== '') {
        if (digits_only($r['fields']['price']) === $qDigits) return true;
        // 枝番の先頭0が落ちた保存形式（数値セル等）でも当たるよう、前半・枝番を分けて照合する
        $qk = price_norm_key($term); $pk = price_norm_key($r['fields']['price']);
        if ($qk !== '' && $qk === $pk) return true;
    }
    if ($qDigits !== '') {
        foreach ($targetCols as $col) {
            if (!isset($r['cells'][$col])) continue;
            foreach (number_tokens($r['cells'][$col]) as $tok) {
                if (!$partial && code_key($tok) === $qKey && strlen($tok) >= 4) return true;
                if ($partial && strpos($tok, $qDigits) !== false) return true; // ゼロ埋め前の数字列そのもので部分一致（埋めた0には当てない）
            }
        }
        // 数字＋文字の語（例：0.1ct）は、数字で一致しなければ文字列としても全列から探す
        if (!preg_match('/^[\d\-\+]+$/u', $term)) {
            foreach (array_keys($r['cells']) as $col) {
                if (isset($r['cells'][$col]) && mb_stripos($r['cells'][$col], $term) !== false) return true;
            }
        }
        return false;
    }
    foreach ($targetCols as $col) {
        if (isset($r['cells'][$col]) && mb_stripos($r['cells'][$col], $term) !== false) return true;
    }
    return false;
}

$builtCache = null; // 日時モードと索引を共有する（同じリクエストで2回作らない）
if ($searched && $baseOk) {
    $built = build_index($BASE_DIR, $EXTS, $SETTINGS, $CACHE_FILE);
    $builtCache = $built;
    $stats = array('files' => count($built['files']), 'rows' => 0);
    $rebuiltFull = !empty($built['rebuilt_full']);
    $errors = $built['errors'];
    // 半角スペースかカンマで区切ると複数語のAND検索（すべての語に一致する行だけヒット）
    $terms = array_values(array_filter(preg_split('/[\s,、，]+/u', $q), function ($t) { return $t !== ''; }));
    if (!$terms && !$filtersActive) $searched = false; // 「,」や空白だけの入力は検索語が無いので未検索扱いにする（全行ヒット防止）。絞り込みだけの検索は可

    foreach ($built['index'] as $rel => $entry) {
        $stats['rows'] += count($entry['rows']);
        $fnHit = $terms ? true : false;
        foreach ($terms as $t) {
            $td = digits_only($t);
            // 数字だけの語はファイル名中の数字列でも照合する。数字＋文字の語（7mm等）は語全体で照合し、文字を捨てない
            if ($td !== '' && $td === halfwidth_digits($t)) { if (strpos(digits_only(basename($rel)), $td) === false) { $fnHit = false; break; } }
            elseif (mb_stripos(basename($rel), $t) === false) { $fnHit = false; break; }
        }
        if ($fnHit && !$filtersActive) $fileNameHits[] = $rel; // 絞り込み使用時はファイル名ヒット（行単位でない）は出さない

        foreach ($entry['rows'] as $r) {
            $hit = true;
            foreach ($terms as $t) {
                if (!row_matches_term($r, $t, $SEARCH_COLS)) { $hit = false; break; }
            }
            if ($hit && ($terms || $filtersActive)) {
                $em = isset($entry['mtime']) ? (int)$entry['mtime'] : 0;
                if ($filtersActive && !row_passes_filters($r, $em, $FILTERS)) continue;
                $r['file'] = $rel; $r['fmtime'] = $em; $results[] = $r;
            }
        }
    }
}

/* ---------------- 日時で最新XX件（ファイルの更新日時の新しい順。再搬入で番号が飛び飛びでも拾える） ---------------- */
$latestN = isset($_GET['latest']) ? (int)$_GET['latest'] : 0;
if ($latestN < 0) $latestN = 0; if ($latestN > 1000) $latestN = 1000;
$latestPreRaw = isset($_GET['lpre']) ? trim((string)$_GET['lpre']) : '';
$latestPre = ''; $latestHead = '';
if ($latestPreRaw !== '') {
    $lt = halfwidth_digits($latestPreRaw);
    if (preg_match('/^(\d+)-(\d{1,4})/', $lt, $mm)) { $latestPre = $mm[1]; $latestHead = $mm[2]; }
    else $latestPre = digits_only($lt);
}
$latestMode = ($latestN > 0);
if ($latestMode && $baseOk) {
    $builtL = $builtCache !== null ? $builtCache : build_index($BASE_DIR, $EXTS, $SETTINGS, $CACHE_FILE);
    $fileNameHits = array(); // 日時モードでは通常検索のファイル名ヒットは出さない
    $stats = array('files' => count($builtL['files']), 'rows' => 0);
    $rebuiltFull = !empty($builtL['rebuilt_full']);
    $errors = $builtL['errors'];
    $pairs = array();
    foreach ($builtL['index'] as $rel => $entry) { $stats['rows'] += count($entry['rows']); $pairs[] = array($rel, $entry); }
    // 絞り込み系列の枝番の桁数（観測最頻値）を先に求める。連番チェック・最終10件と同じ決め方
    $latestWidth = 4;
    if ($latestPre !== '' && $latestHead !== '') {
        $lcL = array();
        foreach ($builtL['index'] as $entry2) foreach ($entry2['rows'] as $r2) {
            $pv2 = halfwidth_digits(trim((string)$r2['fields']['price']));
            if (preg_match('/^(\d+)-(\d+)$/', $pv2, $mm2) && $mm2[1] === $latestPre) $lcL[strlen($mm2[2])] = isset($lcL[strlen($mm2[2])]) ? $lcL[strlen($mm2[2])] + 1 : 1;
        }
        $latestWidth = width_from_lencount($lcL);
    }
    // ファイルを更新日時の新しい順に並べる（同時刻はファイル名順で安定させる）
    usort($pairs, function ($a, $b) {
        $ma = isset($a[1]['mtime']) ? (int)$a[1]['mtime'] : 0; $mb = isset($b[1]['mtime']) ? (int)$b[1]['mtime'] : 0;
        if ($ma !== $mb) return $mb < $ma ? -1 : 1;
        return strcmp($a[0], $b[0]);
    });
    $results = array();
    foreach ($pairs as $pr) {
        if (count($results) >= $latestN) break;
        $rel = $pr[0]; $entry = $pr[1];
        foreach ($entry['rows'] as $r) {
            if ($latestPre !== '') {
                $pv = halfwidth_digits(trim((string)$r['fields']['price']));
                if (!preg_match('/^(\d+)-(\d+)$/', $pv, $mm) || $mm[1] !== $latestPre) continue;
                if ($latestHead !== '') {
                    // 連番チェック・最終10件と揃え、枝番を系列の桁数まで0埋めしてから頭を比べる
                    $padW = max($latestWidth, strlen($mm[2]));
                    if (substr(str_pad($mm[2], $padW, '0', STR_PAD_LEFT), 0, strlen($latestHead)) !== $latestHead) continue;
                }
            }
            if ($filtersActive && !row_passes_filters($r, isset($entry['mtime']) ? (int)$entry['mtime'] : 0, $FILTERS)) continue;
            $r['file'] = $rel; $r['fmtime'] = isset($entry['mtime']) ? (int)$entry['mtime'] : 0;
            $results[] = $r;
            if (count($results) >= $latestN) break;
        }
    }
    $searched = true;
}

/* ---------------- 並び替え（新しい／古い）とページング ---------------- */
$sortMode = isset($_GET['sort']) ? (string)$_GET['sort'] : 'new'; // 既定は「新しい順」
if (!in_array($sortMode, array('new', 'old', 'std'), true)) $sortMode = 'new';
if (($sortMode === 'new' || $sortMode === 'old') && !$latestMode) { // 日時モードは日時の新しい順で固定
    $dir = $sortMode === 'new' ? -1 : 1;
    usort($results, function ($a, $b) use ($dir) {
        $fa = isset($a['fmtime']) ? $a['fmtime'] : 0; $fb = isset($b['fmtime']) ? $b['fmtime'] : 0;
        if ($fa !== $fb) return ($fa < $fb ? -1 : 1) * $dir;
        $c = strcmp($a['file'], $b['file']); if ($c !== 0) return $c;
        return (int)$a['row'] - (int)$b['row'];
    });
}
// 画像のみ表示：Excelに該当が無くても、品番コード検索なら画像URLだけ組み立てて試す（ブラウザ側で読み込み、無ければ自動で消える）
$imgOnly = null;
if ($searched && !$results && $IMG_ON && !empty($terms) && count($terms) === 1) {
    $d0 = digits_only($terms[0]);
    if (strlen($d0) >= 4 && preg_match('/^\d+$/', $d0)) {
        $imgOnly = array('fields' => array('code' => code_key($d0), 'price' => '', 'name' => '', 'group' => ''));
    }
}
$perPage = isset($SETTINGS['per_page']) ? max(10, (int)$SETTINGS['per_page']) : 100;
$totalHits = count($results);
$pageCount = (int)ceil($totalHits / $perPage); if ($pageCount < 1) $pageCount = 1;
$pageNow = isset($_GET['page']) ? (int)$_GET['page'] : 1;
if ($pageNow < 1) $pageNow = 1; if ($pageNow > $pageCount) $pageNow = $pageCount;
$pageResults = array_slice($results, ($pageNow - 1) * $perPage, $perPage);

/* ---------------- 系列の枝番の桁数（観測された長さの最頻値、同数なら大きい方。分布が空なら4） ---------------- */
function width_from_lencount($lc) {
    $best = 4; $bestN = -1;
    foreach ($lc as $len => $cnt) { if ($cnt > $bestN || ($cnt === $bestN && $len > $best)) { $bestN = $cnt; $best = $len; } }
    return $best;
}

/* ---------------- 系列指定のパース（連番チェック・最終10件で共用） ---------------- */
function parse_series_patterns($raw) {
    // スペース／カンマ区切りで複数の系列を同時に指定できる
    $patterns = array();
    $tokens = preg_split('/[\s,、，;；]+/u', halfwidth_digits($raw));
    foreach ($tokens as $tok) {
        $tok = trim($tok); if ($tok === '') continue;
        $pre = ''; $head = '';
        // 「888-5」「888-5XXX」のように、ハイフン後の先頭桁（全体の4桁目）まで固定するパターン
        if (preg_match('/^(\d+)-(\d{1,4})(?:[xX\*]+)?$/u', $tok, $mm)) { $pre = $mm[1]; $head = $mm[2]; }
        elseif (preg_match('/^(\d+)-/u', $tok, $mm)) $pre = $mm[1];
        elseif (preg_match('/^(\d{3})(\d)$/', digits_only($tok), $mm)) { $pre = $mm[1]; $head = $mm[2]; }
        else $pre = digits_only($tok);
        if ($pre === '') continue;
        $key = $head !== '' ? $pre . '-' . $head : $pre;
        $patterns[$key] = array('prefix' => $pre, 'head' => $head, 'key' => $key,
            'display' => $head !== '' ? $pre . '-' . $head . str_repeat('X', max(0, 4 - strlen($head))) : $pre . '-XXXX');
    }
    return array_values($patterns);
}

/* ---------------- 連番チェック（プライス品番の最終番号から10個手前まで） ---------------- */
$seqRaw = isset($_GET['seq']) ? trim((string)$_GET['seq']) : '';
$lastRaw = isset($_GET['last']) ? trim((string)$_GET['last']) : '';
// 統合フォーム（入力欄1つ＋ボタン2つ）から mode=last で来たら「最終10件」として扱う
if ($seqRaw !== '' && $lastRaw === '' && isset($_GET['mode']) && $_GET['mode'] === 'last') { $lastRaw = $seqRaw; $seqRaw = ''; }
$seriesRaw = $seqRaw !== '' ? $seqRaw : $lastRaw;
$seqPatterns = $seqRaw !== '' ? parse_series_patterns($seqRaw) : array();
$lastPatterns = $lastRaw !== '' ? parse_series_patterns($lastRaw) : array();
$seqPrefix = $seqPatterns ? $seqPatterns[0]['prefix'] : '';
$seqHead = $seqPatterns ? $seqPatterns[0]['head'] : '';
$seqKey = $seqPatterns ? $seqPatterns[0]['key'] : '';
$seqDisplay = $seqPatterns ? $seqPatterns[0]['display'] : '';
$seqSeries = array(); $seqHeads = array(); $seqResults = array(); $seqWidths = array();
if ($seqPatterns && $baseOk) {
    $builtSeq = build_index($BASE_DIR, $EXTS, $SETTINGS, $CACHE_FILE);
    $rowsByPre = array(); $lenCount = array();
    foreach ($builtSeq['index'] as $rel => $entry) {
        foreach ($entry['rows'] as $r) {
            $pv = halfwidth_digits(trim((string)$r['fields']['price']));
            if (!preg_match('/^(\d+)-(\d+)$/', $pv, $mm)) continue;
            $pre = $mm[1]; $num = (int)$mm[2];
            if (!isset($seqSeries[$pre]) || $num > $seqSeries[$pre]) $seqSeries[$pre] = $num;
            $lenCount[$pre][strlen($mm[2])] = isset($lenCount[$pre][strlen($mm[2])]) ? $lenCount[$pre][strlen($mm[2])] + 1 : 1;
            $r['file'] = $rel;
            $rowsByPre[$pre][] = array('num' => $num, 'suf' => $mm[2], 'row' => $r);
        }
    }
    ksort($seqSeries);
    // 系列ごとの枝番の桁数＝実際に観測された長さの最頻値（同数なら大きい方）。3桁系列を4桁に0埋めして表示・リンクがずれるのを防ぐ
    foreach ($lenCount as $pre => $lc) $seqWidths[$pre] = width_from_lencount($lc);
    foreach ($seqPatterns as $pat) {
        $byNum = array(); $width = isset($seqWidths[$pat['prefix']]) ? $seqWidths[$pat['prefix']] : 4; $mx2 = null; $mn2 = null; $heads = array();
        $items = isset($rowsByPre[$pat['prefix']]) ? $rowsByPre[$pat['prefix']] : array();
        foreach ($items as $it) {
            $padded2 = str_pad($it['suf'], max($width, strlen($it['suf'])), '0', STR_PAD_LEFT);
            $hd = substr($padded2, 0, max(1, strlen($pat['head'])));
            if (!isset($heads[$hd]) || $it['num'] > $heads[$hd]) $heads[$hd] = $it['num'];
            if ($pat['head'] !== '' && $hd !== $pat['head']) continue;
            if (strlen($it['suf']) > $width) $width = strlen($it['suf']);
            if ($mx2 === null || $it['num'] > $mx2) $mx2 = $it['num'];
            if ($mn2 === null || $it['num'] < $mn2) $mn2 = $it['num'];
            $byNum[$it['num']][] = $it['row'];
        }
        ksort($heads);
        $seqResults[] = $pat + array('info' => array('max' => $mx2, 'min' => $mn2, 'width' => $width, 'byNum' => $byNum), 'heads' => $heads);
        if (count($seqResults) === 1) $seqHeads = $heads;
    }
}
$seqSingle = count($seqResults) === 1;

/* ---------------- 最終10件（系列ごとに、存在する枝番のうち番号の大きい順に10件） ---------------- */
$lastResults = array();
if ($lastPatterns && $baseOk) {
    $builtLast = build_index($BASE_DIR, $EXTS, $SETTINGS, $CACHE_FILE);
    $rowsByPreL = array(); $lenCountL = array();
    foreach ($builtLast['index'] as $rel => $entry) {
        foreach ($entry['rows'] as $r) {
            $pv = halfwidth_digits(trim((string)$r['fields']['price']));
            if (!preg_match('/^(\d+)-(\d+)$/', $pv, $mm)) continue;
            $lenCountL[$mm[1]][strlen($mm[2])] = isset($lenCountL[$mm[1]][strlen($mm[2])]) ? $lenCountL[$mm[1]][strlen($mm[2])] + 1 : 1;
            $r['file'] = $rel;
            $rowsByPreL[$mm[1]][] = array('num' => (int)$mm[2], 'suf' => $mm[2], 'row' => $r);
        }
    }
    // 桁数は連番チェックと同じく系列の実測最頻値（同数なら大きい方）
    $widthsL = array();
    foreach ($lenCountL as $pre => $lc) $widthsL[$pre] = width_from_lencount($lc);
    foreach ($lastPatterns as $pat) {
        $width = isset($widthsL[$pat['prefix']]) ? $widthsL[$pat['prefix']] : 4;
        $byNum = array();
        $items = isset($rowsByPreL[$pat['prefix']]) ? $rowsByPreL[$pat['prefix']] : array();
        foreach ($items as $it) {
            if (strlen($it['suf']) > $width) $width = strlen($it['suf']);
            if ($pat['head'] !== '') {
                $padded = str_pad($it['suf'], max($width, strlen($it['suf'])), '0', STR_PAD_LEFT);
                if (substr($padded, 0, strlen($pat['head'])) !== $pat['head']) continue;
            }
            $byNum[$it['num']][] = $it['row'];
        }
        $total = count($byNum);
        if ($total > 10) { krsort($byNum); $byNum = array_slice($byNum, 0, 10, true); }
        ksort($byNum);
        $lastResults[] = $pat + array('width' => $width, 'byNum' => $byNum, 'total' => $total);
    }
}

// 索引の現況（設定パネル表示用）
if (is_file($CACHE_FILE)) {
    $cj = json_decode((string)@file_get_contents($CACHE_FILE), true);
    if (is_array($cj) && isset($cj['files'])) {
        $n = 0; foreach ($cj['files'] as $e) $n += count($e['rows']);
        $indexInfo = array('files' => count($cj['files']), 'rows' => $n, 'mtime' => filemtime($CACHE_FILE), 'size' => filesize($CACHE_FILE), 'full_built' => isset($cj['full_built']) ? (int)$cj['full_built'] : 0);
    }
}

/* 表示列（カスタム時）の見出しラベル：最初のヒットの見出しから取る。レイアウトの列指定（col）でも引けるようにする */
$displayLabels = array();
$labelCols = $DISPLAY_COLS ? $DISPLAY_COLS : array();
if ($LAYOUT) foreach ($LAYOUT as $e) if ($e['col'] !== '') $labelCols[] = $e['col'];
if ($labelCols && $results) {
    foreach (array_unique($labelCols) as $col) {
        $label = $col . '列';
        foreach ($results as $r) {
            if (!empty($r['headers'][$col])) { $label = $r['headers'][$col]; break; }
        }
        $displayLabels[$col] = $label;
    }
}
function page_url($q, $sortMode, $page) {
    global $latestMode, $latestN, $latestPre, $latestHead, $filterQs;
    if (!empty($latestMode)) {
        $u = '?latest=' . (int)$latestN;
        if ($latestPre !== '') $u .= '&lpre=' . rawurlencode($latestHead !== '' ? $latestPre . '-' . $latestHead : $latestPre);
        $u .= isset($filterQs) ? $filterQs : '';
        if ($page > 1) $u .= '&page=' . $page;
        return $u;
    }
    $u = '?q=' . rawurlencode($q) . (isset($filterQs) ? $filterQs : '');
    if (in_array($sortMode, array('new', 'old', 'std'), true)) $u .= '&sort=' . $sortMode;
    if ($page > 1) $u .= '&page=' . $page;
    return $u;
}
function pager_html($q, $sortMode, $pageNow, $pageCount) {
    if ($pageCount <= 1) return '';
    $h = '<span class="pager">ページ：';
    if ($pageNow > 1) $h .= '<a class="seqbtn" href="' . h(page_url($q, $sortMode, $pageNow - 1)) . '">← 前へ</a>';
    $from = max(1, $pageNow - 3); $to = min($pageCount, $pageNow + 3);
    if ($from > 1) $h .= '<a class="seqbtn" href="' . h(page_url($q, $sortMode, 1)) . '">1</a>…';
    for ($i = $from; $i <= $to; $i++) {
        $h .= '<a class="seqbtn' . ($i === $pageNow ? ' on' : '') . '" href="' . h(page_url($q, $sortMode, $i)) . '">' . $i . '</a>';
    }
    if ($to < $pageCount) $h .= '…<a class="seqbtn" href="' . h(page_url($q, $sortMode, $pageCount)) . '">' . $pageCount . '</a>';
    if ($pageNow < $pageCount) $h .= '<a class="seqbtn" href="' . h(page_url($q, $sortMode, $pageNow + 1)) . '">次へ →</a>';
    return $h . '</span>';
}
function unc_path_for($rel) {
    global $SETTINGS;
    $prefix = rtrim(trim((string)($SETTINGS['unc_prefix'] ?? '')), '\\/');
    if ($prefix === '') return '';
    $prefix = str_replace('/', '\\', $prefix);
    return $prefix . '\\' . str_replace('/', '\\', $rel);
}
function explorer_links($rel) {
    $unc = unc_path_for($rel);
    if ($unc === '') return '';
    $js = json_encode($unc, JSON_HEX_TAG | JSON_HEX_AMP | JSON_HEX_APOS);
    return '<div style="margin-top:3px">'
        . '<a class="seqbtn" style="padding:4px 10px;font-size:12.5px" href="ems-explorer:' . rawurlencode($unc) . '">エクスプローラーで選択</a> '
        . '<button type="button" class="seqbtn" style="padding:4px 10px;font-size:12.5px;cursor:pointer" onclick=\'copyUnc(' . $js . ')\'>パスをコピー</button>'
        . '</div>';
}
function display_value($r, $col) {
    // プライス品番の見出し列は F/G/H をつないだ結合表記を優先
    if (!empty($r['headers'][$col])) {
        $t = preg_replace('/\s+/u', '', $r['headers'][$col]);
        if (strpos($t, 'プライス品番') !== false || strpos($t, 'タグ品番') !== false) {
            if ($r['fields']['price'] !== '') return $r['fields']['price'];
        }
        if (strpos($t, '品番コード') !== false || strpos($t, 'メーカー品番') !== false) {
            if ($r['fields']['code'] !== '') return $r['fields']['code'];
        }
    }
    return isset($r['cells'][$col]) ? $r['cells'][$col] : '';
}
?>
<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Excel横断検索（Excel_Multi-Sheet_Search）｜品番コード → プライス品番</title>
<style>
  body{font-family:"Hiragino Kaku Gothic ProN","Yu Gothic",sans-serif;margin:0;background:#f4f5f7;color:#222}
  .wrap{max-width:1080px;margin:0 auto;padding:20px 14px 48px}
  h1{font-size:20px;margin:8px 0 4px}
  .sub{color:#555;font-size:13px;margin-bottom:16px}
  form.search{display:flex;gap:8px;flex-wrap:wrap}
  form.search input[type=text]{flex:1;min-width:220px;font-size:18px;padding:10px 12px;border:1px solid #bbb;border-radius:8px}
  details.adv{flex:1 1 100%;background:#fff;border:1px solid #ddd;border-radius:8px;padding:10px 12px}
  details.adv summary{cursor:pointer;font-weight:700}
  .advgrid{display:flex;flex-wrap:wrap;gap:8px 16px;margin-top:10px;align-items:center}
  .advgrid label{font-size:13px;color:#555}
  .advgrid input[type=text],.advgrid input[type=number],.advgrid input[type=date],.advgrid select{padding:7px 9px;border:1px solid #bbb;border-radius:6px;font-size:14px}
  .advgrid input[type=date]{cursor:pointer}
  body.dark details.adv{background:#211a12;border-color:#4a3a22}
  body.dark .advgrid label{color:#cbbd9d}
  body.dark .advgrid input,body.dark .advgrid select{background:#171310;color:#e9dfcd;border-color:#6b5322}
  form.search button{font-size:16px;padding:10px 22px;border:0;border-radius:8px;background:#1f6f43;color:#fff;cursor:pointer}
  .hint{font-size:12.5px;color:#555;margin-top:8px}
  .stats{font-size:13px;color:#444;margin:18px 0 8px}
  table{width:100%;border-collapse:collapse;background:#fff;font-size:14px}
  th,td{border:1px solid #ddd;padding:7px 8px;text-align:left;vertical-align:top}
  th{background:#eef3f0;white-space:nowrap}
  td.price{font-weight:700;font-size:16px;white-space:nowrap}
  td.num{text-align:right;white-space:nowrap}
  .file a{color:#1f6f43}
  .seqbtn{display:inline-block;padding:8px 14px;border:1px solid #1f6f43;border-radius:8px;background:#fff;color:#1f6f43;text-decoration:none;font-size:14px;margin:0 6px 6px 0}
  .seqbtn.on{background:#1f6f43;color:#fff}
  body.dark .seqbtn{background:#211a12;color:#ff9e3d;border-color:#b35c00}
  body.dark .seqbtn.on{background:#b35c00;color:#fff}
  tr.miss td{background:#fff4f4;color:#a33}
  body.dark tr.miss td{background:#2c1717;color:#e5a3a3}
  .loc{color:#777;font-size:12px}
  .muted{color:#777;font-size:12.5px}
  .none,.warn{background:#fff;border:1px solid #ddd;border-radius:8px;padding:16px}
  .warn{border-color:#e5c07b;background:#fffaf0;margin-bottom:14px}
  .err{background:#fff4f4;border:1px solid #e5b4b4;border-radius:8px;padding:10px 14px;font-size:13px;margin-top:14px}
  details.settings{margin-top:28px;background:#fff;border:1px solid #ddd;border-radius:8px;padding:12px 16px}
  details.settings summary{cursor:pointer;font-weight:700}
  .sgrid{display:grid;grid-template-columns:150px 1fr;gap:8px 12px;margin-top:12px;font-size:14px;align-items:center}
  .sgrid input[type=text],.sgrid input[type=number],.sgrid select{padding:7px 9px;border:1px solid #bbb;border-radius:6px;font-size:14px;width:100%;box-sizing:border-box}
  .sgrid .note{grid-column:2;color:#777;font-size:12px}
  .sbtn{margin-top:12px;display:flex;gap:8px;flex-wrap:wrap}
  .sbtn button{padding:8px 18px;border:0;border-radius:7px;background:#1f6f43;color:#fff;cursor:pointer}
  .sbtn button.sub2{background:#666}
  @media(max-width:760px){
    .sgrid{grid-template-columns:1fr} .sgrid .note{grid-column:1}
    table.rlist, table.rlist tbody, table.rlist tr, table.rlist td{display:block;width:auto}
    table.rlist tr.rhead{display:none}
    table.rlist tr{border:1px solid #c9c9c9;border-radius:10px;margin:10px 0;padding:8px 10px;background:rgba(255,255,255,.65)}
    body.dark table.rlist tr{border-color:#5a4632;background:rgba(30,22,14,.65)}
    table.rlist td{border:0;border-bottom:1px dashed rgba(0,0,0,.1);padding:4px 0;text-align:left}
    table.rlist td:last-child{border-bottom:0}
    table.rlist td::before{content:attr(data-label);display:block;font-size:11px;font-weight:600;color:#888}
    table.rlist td.price{font-size:16px}
  }

  #bgcanvas{position:fixed;inset:0;z-index:0;pointer-events:none}
  .wrap{position:relative;z-index:1}
  body.dark{background:#16120d;color:#e9dfcd}
  body.dark .sub,body.dark .hint{color:#b8a888}
  body.dark .stats{color:#cbbfa5}
  body.dark table{background:#211a12}
  body.dark th,body.dark td{border-color:#4a3a22}
  body.dark th{background:#2c2317}
  body.dark .file a{color:#ff9e3d}
  body.dark .loc{color:#a08c66}
  body.dark .muted{color:#a08c66}
  body.dark .none,body.dark details.settings{background:#211a12;border-color:#4a3a22}
  body.dark .warn{background:#2a2113;border-color:#8a6d1f}
  body.dark .err{background:#2c1717;border-color:#7a3a3a}
  body.dark input[type=text],body.dark input[type=number],body.dark select{background:#171310;color:#e9dfcd;border-color:#6b5322}
  body.dark form.search button,body.dark .sbtn button{background:#b35c00}
  body.dark .sbtn button.sub2{background:#555}
  body.dark a{color:#ff9e3d}

  .modal-bg{position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:60;display:none}
  .modal{background:#fff;border-radius:10px;max-width:660px;margin:5vh auto;padding:16px 18px;max-height:86vh;overflow:auto;box-shadow:0 8px 30px rgba(0,0,0,.3)}
  body.dark .modal{background:#211a12}
  .lrow{display:flex;gap:6px;align-items:center;margin-bottom:6px;flex-wrap:wrap}
  .lrow select,.lrow input{padding:6px 8px;border:1px solid #bbb;border-radius:6px;font-size:13.5px}
  .edbtn{padding:7px 13px;border:0;border-radius:7px;background:#666;color:#fff;cursor:pointer;font-size:13.5px}
  .edbtn.mv{padding:5px 9px}
  body.dark a{color:#f0a35e}
  .file details{margin-top:1px}
  .file summary{cursor:pointer;color:#888;font-size:12px}
</style>
<script>
function copyUnc(t){
  function done(){ alert('パスをコピーしました：' + t); }
  if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(t).then(done, function(){ fallback(); }); }
  else fallback();
  function fallback(){ var ta=document.createElement('textarea'); ta.value=t; document.body.appendChild(ta); ta.select(); try{ document.execCommand('copy'); done(); }catch(e){ prompt('このパスをコピーしてください', t); } ta.remove(); }
}
function imgMissing(img){
  var t = (img.parentNode && img.parentNode.tagName === 'A') ? img.parentNode : img;
  var sp = document.createElement('span');
  sp.className = 'loc'; sp.textContent = 'ありません';
  t.replaceWith(sp);
}
function imgRemove(img){
  if (img && img.parentNode) img.parentNode.removeChild(img);
}
</script>
</head>
<body<?php echo $BG_MODE === 'black' ? ' class="dark"' : ''; ?>>
<?php if ($BG_MODE !== 'off' && $NODES_SHOW): ?>
<canvas id="bgcanvas"></canvas>
<script>
var BG_MODE = '<?php echo $BG_MODE; ?>', BG_N = <?php echo (int)$BG_COUNT; ?>;
var BG_PALS = {
  on:    {n:'100,116,139', l:'100,116,139', na:0.55, la:0.30},
  light: {n:'37,99,235',   l:'37,99,235',   na:0.60, la:0.34},
  black: {n:'255,150,40',  l:'255,120,20',  na:0.80, la:0.42}
};
var bgRun = false, bgCv = null, bgCtx = null, bgNS = [], bgW = 0, bgH = 0;
function bgResize(){ if (bgCv) { bgW = bgCv.width = window.innerWidth; bgH = bgCv.height = window.innerHeight; } }
window.addEventListener('resize', bgResize);
function bgTick(){
  if (!bgRun) return;
  var P = BG_PALS[BG_MODE] || BG_PALS.on, LINK = 130;
  bgCtx.clearRect(0, 0, bgW, bgH);
  var i, j, a, b, dx, dy, d;
  for (i = 0; i < bgNS.length; i++) {
    a = bgNS[i]; a.x += a.vx; a.y += a.vy;
    if (a.x < 0) a.x += bgW; if (a.x > bgW) a.x -= bgW;
    if (a.y < 0) a.y += bgH; if (a.y > bgH) a.y -= bgH;
  }
  for (i = 0; i < bgNS.length; i++) for (j = i + 1; j < bgNS.length; j++) {
    a = bgNS[i]; b = bgNS[j];
    dx = a.x - b.x; dy = a.y - b.y; d = Math.sqrt(dx*dx + dy*dy);
    if (d < LINK) {
      bgCtx.strokeStyle = 'rgba(' + P.l + ',' + (P.la * (1 - d / LINK)).toFixed(3) + ')';
      bgCtx.lineWidth = 1;
      bgCtx.beginPath(); bgCtx.moveTo(a.x, a.y); bgCtx.lineTo(b.x, b.y); bgCtx.stroke();
    }
  }
  for (i = 0; i < bgNS.length; i++) {
    a = bgNS[i];
    bgCtx.fillStyle = a.g ? 'rgba(110,220,130,' + P.na + ')' : 'rgba(' + P.n + ',' + P.na + ')';
    bgCtx.beginPath(); bgCtx.arc(a.x, a.y, 1.6, 0, 6.2832); bgCtx.fill();
  }
  requestAnimationFrame(bgTick);
}
function bgStart(){
  bgCv = document.getElementById('bgcanvas');
  if (!bgCv || bgRun) return;
  bgCtx = bgCv.getContext('2d'); bgResize();
  if (!bgNS.length) {
    for (var i = 0; i < BG_N; i++) bgNS.push({x: Math.random()*bgW, y: Math.random()*bgH, vx: (Math.random()-0.5)*0.35, vy: (Math.random()-0.5)*0.35, g: (BG_MODE === 'black' && i % 6 === 0)});
  }
  bgRun = true; requestAnimationFrame(bgTick);
}
bgStart();
</script>
<?php endif; ?>
<?php
// ===== 権限チェック（警告内とポップアップで共用するため、HTMLを先に組み立てる） =====
ob_start();
  // ===== 権限チェック（実際に読めるか・書けるかをその場でテストする） =====
  $envPuid = getenv('PUID'); $envPgid = getenv('PGID');
  $runName = '?'; $runUid = '?'; $runGid = '?';
  if (function_exists('posix_getpwuid') && function_exists('posix_geteuid')) {
      $pw = @posix_getpwuid(posix_geteuid());
      if ($pw) { $runName = $pw['name']; $runUid = $pw['uid']; $runGid = $pw['gid']; }
  }
  $workList = @scandir($BASE_DIR);
  $workReadable = ($workList !== false);
  $idxWritable = false; $idxNote = '';
  if (is_dir($INDEX_DIR)) {
      $tmpf = @tempnam($INDEX_DIR, '.permtest_');
      if ($tmpf !== false) { $idxWritable = true; @unlink($tmpf); }
      else $idxNote = '（tempnam失敗）';
  }
  $okNg = function ($b) { return $b ? '<b style="color:#2e7d32">OK</b>' : '<b style="color:#c62828">NG</b>'; };
  echo '<div style="margin-top:8px"><b>権限チェック</b><ul style="margin:4px 0 0 18px;padding:0">';
  echo '<li>環境変数 PUID: ' . ($envPuid === false || $envPuid === '' ? '（未設定）' : h((string)$envPuid)) . ' / PGID: ' . ($envPgid === false || $envPgid === '' ? '（未設定）' : h((string)$envPgid)) . '</li>';
  echo '<li>実行ユーザー: ' . h($runName) . '（UID: ' . h((string)$runUid) . ' / GID: ' . h((string)$runGid) . '）</li>';
  echo '<li>検索フォルダ ' . h($BASE_DIR) . ' の読み取り: ' . $okNg($workReadable) . ($workReadable ? '（中身 ' . count($workList) . ' 件）' : '') . '</li>';
  echo '<li>索引フォルダ ' . h($INDEX_DIR) . ' の書き込み: ' . $okNg($idxWritable) . h($idxNote) . '</li>';
  echo '<li>/Index マウント: ' . ($INDEX_MOUNTED ? 'あり' : '<b style="color:#c62828">なし（ボリューム未割り当ての可能性）</b>') . '</li>';
  echo '<li>/Index 書込可否: ' . (is_dir('/Index') ? (is_writable('/Index') ? 'OK' : '<b style="color:#c62828">NG（書けません）</b>') : 'フォルダなし') . '</li>';
  echo '</ul>';
  if ($envPuid !== false && $envPuid !== '' && (string)$runUid !== (string)$envPuid) {
      echo '<span class="muted">※ PUID は指定されていますが実行UIDに反映されていません。コンテナが再作成されていないか、古いイメージの可能性があります（イメージの更新＋作り直しをしてください）。</span><br>';
  }
  if ($envPgid !== false && $envPgid !== '' && (string)$runGid !== (string)$envPgid) {
      echo '<span class="muted">※ PGID は指定されていますが実行GIDに反映されていません。イメージ v1.3 以降で解消します。</span><br>';
  }
  if (is_dir('/Index') && !is_writable('/Index')) {
      echo '<span class="muted">※ /Index に書けません。フォルダの所有者が「33」（www-data）と表示されるのは正常です（NASに存在しない番号のUIDでも動作します）。原因は所有者ではなく、フォルダのACLに書き込み許可のエントリが無いことです。File Station で Index フォルダの「権限」タブを開き、everyone に読み取り＋書き込みを許可してください（適用先：このフォルダ、子フォルダ、ファイル）。</span><br>';
  }
  if ($workReadable === false && (string)$runUid === (string)@fileowner($BASE_DIR)) {
      echo '<span class="muted">※ UIDは所有者と一致しているのに読めません。Synology の ACL 管理フォルダ（権限表示 0000）の可能性があります。その場合は File Station の権限で「everyone」に読み取りを付けるのが確実です。</span><br>';
  }
  echo '</div>';
$PERM_HTML = ob_get_clean();
?>
<div class="wrap">
  <h1>Excel横断検索（Excel_Multi-Sheet_Search）</h1>
  <div class="sub">品番コードから「プライス品番・タグ品番（999-XXXX）」を探します。対象フォルダ＋子フォルダ内の全Excelが対象です（日本語フォルダ・日本語ファイル名対応）。</div>

  <?php if (!$baseOk || $IDX_WARN): ?>
  <div class="warn"><?php if (!$baseOk): ?><b>検索フォルダが見つからないか、読み取り権限がありません：</b><?php echo h($BASE_DIR); ?><br>
  Docker のボリューム指定（例：<code>/Work</code>）か、下の設定の「検索フォルダ」を確認してください。<br><?php else: ?><b>索引フォルダ（/Index）に書き込めないか、ボリュームが割り当たっていません。</b>設定と索引がコンテナ内に保存されるため、更新・リセットで消えます。<br><?php endif; ?>
  <?php
  $diag = array();
  $diag[] = 'フォルダ存在: ' . (is_dir($BASE_DIR) ? 'あり' : 'なし');
  if (is_dir($BASE_DIR)) {
      $diag[] = '権限: ' . substr(sprintf('%o', @fileperms($BASE_DIR)), -4);
      $diag[] = '所有者UID: ' . @fileowner($BASE_DIR);
  }
  if (function_exists('posix_geteuid')) $diag[] = '実行中UID: ' . posix_geteuid();
  echo '<span class="muted">診断: ' . h(implode(' / ', $diag)) . '</span><br>';
  ?>
  <span class="muted">フォルダの所有者と実行中UIDが違う場合は、コンテナの環境変数 PUID / PGID に所有者のUID/GID（例：1026 / 100）を指定すると読めるようになります。</span><br>
  <span class="muted">※ Synology 等の ACL 管理フォルダでは、対象フォルダ自体に閲覧権限を付ける方が確実です。File Station の権限設定で「everyone」に読み取り（一覧表示／データの読取り＋フォルダ間の移動／実行ファイル＋属性の読み取り）を付けてください。</span>
  <?php echo $PERM_HTML; ?>
  </div>
  <?php endif; ?>
  <?php if (isset($_GET['saved']) && $_GET['saved'] === '1'): ?><div class="stats">設定を保存しました（索引は次回検索時に自動で作り直されます）。</div><?php elseif (isset($_GET['saved'])): ?><div class="err"><b>設定を保存できませんでした。</b>索引フォルダ（<?php echo h($INDEX_DIR); ?>）への書き込み権限を確認してください。このままでは設定は反映されていません。<?php echo $PERM_HTML; ?></div><?php endif; ?>
  <?php if ($displayTrunc): ?><div class="warn">表示列は最大10個までです。先頭の10個を適用しています。</div><?php endif; ?>

  <?php if ($IDX_WARN): ?>
  <div class="warn" style="border-color:#e0245e;color:#b3003b;background:#fff0f3">警告：索引と設定の保存先が /Index になっていません（現在：<?php echo h($INDEX_DIR); ?>）。このままだとコンテナの更新・リセットで設定と索引が消えます。/Index フォルダへの書き込み権限（File Station で権限付与）か、ボリューム割り当てを確認してください。詳細は上部の「権限チェック」を見てください。</div>
  <?php endif; ?>
  <form class="search" method="get" action="">
    <input type="text" name="q" value="<?php echo h($q); ?>" placeholder="品番コード（8桁）例: 12345678" enterkeyhint="search" autofocus>
    <button type="submit">検索</button>
    <details class="adv"<?php echo $filtersActive ? ' open' : ''; ?>>
      <summary>こだわり絞り込み（期間・系列・金額）</summary>
      <div class="advgrid">
        <label>期間（ファイル更新日） <input type="date" name="ffrom" value="<?php echo h($fFrom); ?>"> 〜 <input type="date" name="fto" value="<?php echo h($fTo); ?>"></label>
        <label>系列（先頭3桁・複数可） <input type="text" name="fpre" value="<?php echo h($fPreRaw); ?>" placeholder="例: 612, 614" style="width:130px"></label>
        <label>金額 <select name="famt"><option value="base_price"<?php echo $fAmt === 'base_price' ? ' selected' : ''; ?>>価格</option><option value="sell"<?php echo $fAmt === 'sell' ? ' selected' : ''; ?>>売価</option><option value="cost"<?php echo $fAmt === 'cost' ? ' selected' : ''; ?>>原価</option></select></label>
        <label>下限 <input type="number" name="fmin" value="<?php echo h($fMinRaw); ?>" placeholder="なし" style="width:110px"></label>
        <label>上限 <input type="number" name="fmax" value="<?php echo h($fMaxRaw); ?>" placeholder="なし" style="width:110px"></label>
      </div>
      <div class="hint">キーワードと組み合わせて使えます（AND）。キーワード空欄で絞り込みだけの検索もできます。期間はファイルの更新日時、金額は選んだ金額列の値で判定します</div>
      <div style="margin-top:8px"><button type="button" class="edbtn" onclick="clearFilters(this)">こだわり条件をクリア</button> <span style="font-size:12px;color:#777">押すと期間・系列・金額を全部消して再検索します</span></div>
    </details>
  </form>
  <form class="search" method="get" action="" style="margin-top:10px">
    <input type="text" name="seq" value="<?php echo h($seriesRaw); ?>" placeholder="系列の先頭（例: 123）／ 4桁目まで固定（例: 888-5）／ 複数可（例: 123 888-5）" autocomplete="off">
    <button type="submit" name="mode" value="seq">連番チェック</button>
    <button type="submit" name="mode" value="last">最終10件</button>
  </form>
  <div class="hint">系列は先頭3桁だけでOKです（例：123-XXX なら「123」、852-XXXX なら「852」）。888-5XXX のように4桁目が固定の系列は「888-5」と入力すると、その範囲だけを表示します。「612-111」のように枝番の途中まで入力すれば、その範囲だけに絞れます（612-111X の範囲）。スペース区切りで複数まとめて指定もできます（例：「123 888-5 852」）。連番チェックは最終番号から10個手前までを欠番も含めて表示し、最終10件は実際に存在するものを番号の大きい順に10件だけ表示します。</div>
  <form class="search" method="get" action="" style="margin-top:10px">
    <input type="text" name="lpre" value="<?php echo h($latestPreRaw); ?>" placeholder="絞り込み（任意）例: 123 / 612-111" autocomplete="off" style="flex:0 1 230px">
    <input type="number" name="latest" value="<?php echo $latestN > 0 ? (int)$latestN : 20; ?>" min="1" max="1000" style="flex:0 0 90px" aria-label="件数">
    <span style="align-self:center">件</span>
    <button type="submit">日時で最新を取得</button>
  </form>
  <div class="hint">ファイルの更新日時の新しい順に、指定した件数だけ行を表示します。再搬入などでプライス品番が飛び飛びでも、最近入ったものから拾えます。先頭3桁を入れるとその系列だけに絞ります（空欄なら全系列）。「612-111」のように枝番の途中まで入れると、さらに細かく絞れます。</div>
  <div class="hint">入力例：品番コード <b>12345678</b>（8桁・完全一致）／ 途中までの数字でも部分一致 ／ <b>999-0001</b> プライス品番からも可 ／ 商品名でも可 ／ 半角スペースかカンマで区切ると<b>AND検索</b>（例：「アコヤ 0.1ct」→ 両方の言葉を含む商品だけ） ／ <b>614-</b> のような先頭指定（プライス品番の系列）と文字の組み合わせも可（例：「614- 7mm」→ 614系列で 7mm を含む商品だけ。「614-111 7mm」のように枝番の途中まで指定も可） ／ 系列だけの数字でも可（例：「612 ロゼ」→ 612系列で「ロゼ」を含む商品だけ） ／ セル内に「12345678+12345679」と複数入っている場合も個別にヒットします ／ 連番（999-XXXX など）の最終番号と10個手前までの確認は、検索結果に出る「連番チェック」ボタンから</div>

<?php foreach ($seqResults as $sres): $seqPrefix = $sres['prefix']; $seqHead = $sres['head']; $seqKey = $sres['key']; $seqDisplay = $sres['display']; $seqInfo = $sres['info']; $seqHeads = $sres['heads']; ?>
  <div class="stats">連番チェック：<b><?php echo h($seqDisplay); ?></b> 系列</div>
  <?php if ($seqSingle && $seqSeries): ?>
  <div>系列を選ぶ：
    <?php foreach ($seqSeries as $pre => $mx): ?><a class="seqbtn<?php echo (string)$pre === $seqPrefix ? ' on' : ''; ?>" href="?seq=<?php echo h($pre); ?>"><?php echo h($pre); ?>-（最終 <?php echo h($pre . '-' . str_pad((string)$mx, isset($seqWidths[$pre]) ? $seqWidths[$pre] : 4, '0', STR_PAD_LEFT)); ?>）</a><?php endforeach; ?>
  </div>
  <?php endif; ?>
  <?php if ($seqSingle && $seqInfo['width'] >= 4 && (count($seqHeads) > 1 || $seqHead !== '')): ?>
  <div>4桁目で絞る：
    <a class="seqbtn<?php echo $seqHead === '' ? ' on' : ''; ?>" href="?seq=<?php echo h($seqPrefix); ?>"><?php echo h($seqPrefix); ?>-全部</a>
    <?php foreach ($seqHeads as $hd => $mx): ?><a class="seqbtn<?php echo (string)$hd === $seqHead ? ' on' : ''; ?>" href="?seq=<?php echo h($seqPrefix . '-' . $hd); ?>"><?php echo h($seqPrefix . '-' . $hd); ?>（最終 <?php echo h($seqPrefix . '-' . str_pad((string)$mx, $seqInfo['width'], '0', STR_PAD_LEFT)); ?>）</a><?php endforeach; ?>
  </div>
  <?php endif; ?>
  <?php if ($seqInfo && $seqInfo['max'] !== null): ?>
  <?php $mx = $seqInfo['max']; $w = $seqInfo['width']; $from = max($seqInfo['min'], $mx - 10); ?>
  <div class="stats">最終番号は <b><?php echo h($seqPrefix . '-' . str_pad((string)$mx, $w, '0', STR_PAD_LEFT)); ?></b> です。その10個手前（<?php echo h($seqPrefix . '-' . str_pad((string)$from, $w, '0', STR_PAD_LEFT)); ?>）から最終までを表示します（無い番号は欠番として表示）。</div>
  <table class="rlist">
    <tr class="rhead"><th>プライス品番</th><th>有無</th><th>商品名</th><th>品番コード</th><th>Excel名</th></tr>
    <?php for ($n = $from; $n <= $mx; $n++): $tag = $seqPrefix . '-' . str_pad((string)$n, $w, '0', STR_PAD_LEFT); ?>
      <?php if (isset($seqInfo['byNum'][$n])): foreach ($seqInfo['byNum'][$n] as $r): ?>
    <tr>
      <td class="price" data-label="プライス品番"><a href="?q=<?php echo rawurlencode($tag); ?>"><?php echo h($tag); ?></a><?php if ($n === $mx): ?>（最終）<?php endif; ?></td>
      <td data-label="有無">あり</td>
      <td data-label="商品名"><?php echo h($r['fields']['name']); ?></td>
      <td data-label="品番コード"><?php echo h($r['fields']['code']); ?></td>
      <td class="file" data-label="Excel名"><a href="?dl=<?php echo rawurlencode($r['file']); ?>"><?php echo h(basename($r['file'])); ?></a><div class="loc"><?php echo (int)$r['row']; ?>行目</div><?php echo explorer_links($r['file']); ?></td>
    </tr>
      <?php endforeach; else: ?>
    <tr class="miss">
      <td class="price" data-label="プライス品番"><?php echo h($tag); ?></td>
      <td data-label="有無">なし（欠番）</td>
      <td data-label="商品名">―</td><td data-label="品番コード">―</td><td data-label="Excel名">―</td>
    </tr>
      <?php endif; ?>
    <?php endfor; ?>
  </table>
  <?php else: ?>
  <div class="none">「<?php echo h($seqKey); ?>」で始まるプライス品番は見つかりませんでした。</div>
  <?php endif; ?>
<?php endforeach; ?>

<?php foreach ($lastResults as $lres): $lPre = $lres['prefix']; $lW = $lres['width']; $lByNum = $lres['byNum']; $lMax = $lByNum ? max(array_keys($lByNum)) : null; ?>
  <div class="stats">最終10件：<b><?php echo h($lres['display']); ?></b> 系列（存在するものだけを表示）<?php if ($lres['total'] > count($lByNum)): ?> ／ 系列全体 <?php echo (int)$lres['total']; ?> 件のうち、番号の大きい順に <?php echo count($lByNum); ?> 件<?php endif; ?></div>
  <?php if ($lByNum): ?>
  <table class="rlist">
    <tr class="rhead"><th>プライス品番</th><th>商品名</th><th>品番コード</th><th>Excel名</th></tr>
    <?php foreach ($lByNum as $n => $rowsL): $tag = $lPre . '-' . str_pad((string)$n, $lW, '0', STR_PAD_LEFT); foreach ($rowsL as $r): ?>
    <tr>
      <td class="price" data-label="プライス品番"><a href="?q=<?php echo rawurlencode($tag); ?>"><?php echo h($tag); ?></a><?php if ($n === $lMax): ?>（最終）<?php endif; ?></td>
      <td data-label="商品名"><?php echo h($r['fields']['name']); ?></td>
      <td data-label="品番コード"><?php echo h($r['fields']['code']); ?></td>
      <td class="file" data-label="Excel名"><a href="?dl=<?php echo rawurlencode($r['file']); ?>"><?php echo h(basename($r['file'])); ?></a><div class="loc"><?php echo (int)$r['row']; ?>行目</div><?php echo explorer_links($r['file']); ?></td>
    </tr>
    <?php endforeach; endforeach; ?>
  </table>
  <?php else: ?>
  <div class="none">「<?php echo h($lres['key']); ?>」で始まるプライス品番は見つかりませんでした。</div>
  <?php endif; ?>
<?php endforeach; ?>

<?php if ($searched): ?>
  <?php if ($baseOk): ?>
  <?php if ($latestMode): ?>
  <div class="stats">
    日時で最新 <b><?php echo count($results); ?></b> 件（ファイルの更新日時の新しい順<?php if ($latestPre !== ''): ?>／系列 <?php echo h($latestHead !== '' ? $latestPre . '-' . $latestHead : $latestPre); ?>- で絞り込み<?php endif; ?>）<?php if ($filterDesc !== ''): ?> ／ 絞り込み：<?php echo h($filterDesc); ?><?php endif; ?>
    ／ 検索対象：Excel <?php echo (int)$stats['files']; ?> ファイル ／ 索引行 <?php echo (int)$stats['rows']; ?> 件<?php if (!empty($rebuiltFull)): ?> ／ 索引を全再構築しました（3時間ごとの自動）<?php endif; ?><?php if ($pageCount > 1): ?>（全<?php echo $pageCount; ?>ページ中 <?php echo $pageNow; ?>ページ目）<?php endif; ?>
  </div>
  <?php else: ?>
  <div class="stats">
    検索対象：Excel <?php echo (int)$stats['files']; ?> ファイル ／ 索引行 <?php echo (int)$stats['rows']; ?> 件<?php if (!empty($rebuiltFull)): ?> ／ 索引を全再構築しました（3時間ごとの自動）<?php endif; ?>
    → ヒット <b><?php echo count($results); ?></b> 件<?php if ($pageCount > 1): ?>（全<?php echo $pageCount; ?>ページ中 <?php echo $pageNow; ?>ページ目）<?php endif; ?><?php if ($filterDesc !== ''): ?> ／ 絞り込み：<?php echo h($filterDesc); ?><?php endif; ?>
  </div>
  <?php endif; ?>

  <?php if ($results): ?>
  <?php
    $resPrefixes = array();
    foreach ($results as $r) {
        $pv = halfwidth_digits(trim((string)$r['fields']['price']));
        if (preg_match('/^(\d+)-(\d+)$/', $pv, $mm) && !in_array($mm[1], $resPrefixes, true)) $resPrefixes[] = $mm[1];
    }
  ?>
  <?php if ($resPrefixes): ?>
  <div>系列：
    <?php foreach ($resPrefixes as $pre): ?><a class="seqbtn" href="?seq=<?php echo h($pre); ?>"><?php echo h($pre); ?>- 連番チェック</a><a class="seqbtn" href="?last=<?php echo h($pre); ?>"><?php echo h($pre); ?>- 最終10件</a><?php endforeach; ?>
  </div>
  <?php endif; ?>
  <?php if (!$latestMode): ?>
  <div>並び順：
    <a class="seqbtn<?php echo $sortMode === 'std' ? ' on' : ''; ?>" href="<?php echo h(page_url($q, 'std', 1)); ?>">標準（ファイル名順）</a>
    <a class="seqbtn<?php echo $sortMode === 'new' ? ' on' : ''; ?>" href="<?php echo h(page_url($q, 'new', 1)); ?>">新しい順（ファイル更新日）</a>
    <a class="seqbtn<?php echo $sortMode === 'old' ? ' on' : ''; ?>" href="<?php echo h(page_url($q, 'old', 1)); ?>">古い順</a>
    <?php echo pager_html($q, $sortMode, $pageNow, $pageCount); ?>
  </div>
  <?php endif; ?>
  <table class="rlist">
    <tr class="rhead">
      <?php if ($LAYOUT): ?>
        <?php foreach ($LAYOUT as $e): ?><th><?php echo h(layout_label($e, $displayLabels)); ?></th><?php endforeach; ?>
      <?php elseif ($DISPLAY_COLS): ?>
        <?php foreach ($DISPLAY_COLS as $col): ?><th><?php echo h($displayLabels[$col]); ?><br><span class="loc"><?php echo h($col); ?>列</span></th><?php endforeach; ?>
      <?php else: ?>
        <th>プライス品番<br>タグ品番</th><th>品番コード</th><th>商品名</th>
        <th>グループ</th><th>推定売価</th><th>基準価格</th>
        <th>推定原価</th><th>スペック</th>
      <?php endif; ?>
      <?php if (!$LAYOUT): ?><th>Excel名</th><?php endif; ?>
      <?php if (!$LAYOUT && $IMG_ON): ?><th>画像</th><?php endif; ?>
    </tr>
    <?php foreach ($pageResults as $r): ?>
    <tr>
      <?php if ($LAYOUT): ?>
        <?php foreach ($LAYOUT as $e): ?>
          <?php if ($e['key'] === 'image'): ?>
      <td data-label="画像"><?php echo img_cell($r, $SETTINGS['image_tpl'] ?? ''); ?></td>
          <?php elseif ($e['key'] === 'file'): ?>
      <td class="file" data-label="Excel名">
        <a href="?dl=<?php echo rawurlencode($r['file']); ?>"><?php echo h(basename($r['file'])); ?></a>
        <div class="loc"><?php echo (int)$r['row']; ?>行目</div>
        <?php if ($latestMode && !empty($r['fmtime'])): ?><div class="loc"><?php echo date('Y/m/d H:i', (int)$r['fmtime']); ?></div><?php endif; ?>
        <details><summary>フォルダ・シート</summary>
        <div class="loc"><?php echo h(dirname($r['file']) === '.' ? '（親フォルダ）' : dirname($r['file'])); ?><br>
        <?php echo !empty($r['sno']) ? 'シート' . (int)$r['sno'] . '枚目' : h($r['sheet']); ?></div>
        </details>
        <?php echo explorer_links($r['file']); ?>
      </td>
          <?php else: list($lv, $lc) = layout_value($r, $e); ?>
      <td data-label="<?php echo h(layout_label($e, $displayLabels)); ?>"<?php echo $lc !== '' ? ' class="' . $lc . '"' : ''; ?>><?php echo h($lv); ?><?php if ($e['key'] === 'name') echo age_div($r); ?></td>
          <?php endif; ?>
        <?php endforeach; ?>
      <?php elseif ($DISPLAY_COLS): ?>
        <?php foreach ($DISPLAY_COLS as $col): ?><td data-label="<?php echo h($displayLabels[$col]); ?>"><?php echo h(display_value($r, $col)); ?></td><?php endforeach; ?>
      <?php else: ?>
        <td class="price" data-label="プライス品番・タグ品番"><?php echo h($r['fields']['price']); ?></td>
        <td data-label="品番コード"><?php echo h($r['fields']['code']); ?></td>
        <td data-label="商品名"><?php echo h($r['fields']['name']); ?><?php echo age_div($r); ?></td>
        <td data-label="グループ"><?php echo h($r['fields']['group']); ?></td>
        <td class="num" data-label="推定売価"><?php echo h(fmt_money($r['fields']['sell'])); ?></td>
        <td class="num" data-label="基準価格"><?php echo h(fmt_money($r['fields']['base_price'])); ?></td>
        <td class="num" data-label="推定原価"><?php echo h(fmt_money($r['fields']['cost'])); ?></td>
        <td data-label="スペック"><?php echo h($r['fields']['spec']); ?></td>
      <?php endif; ?>
      <?php if (!$LAYOUT): ?>
      <td class="file" data-label="Excel名">
        <a href="?dl=<?php echo rawurlencode($r['file']); ?>"><?php echo h(basename($r['file'])); ?></a>
        <div class="loc"><?php echo (int)$r['row']; ?>行目</div>
        <?php if ($latestMode && !empty($r['fmtime'])): ?><div class="loc"><?php echo date('Y/m/d H:i', (int)$r['fmtime']); ?></div><?php endif; ?>
        <details><summary>フォルダ・シート</summary>
        <div class="loc"><?php echo h(dirname($r['file']) === '.' ? '（親フォルダ）' : dirname($r['file'])); ?><br>
        <?php echo !empty($r['sno']) ? 'シート' . (int)$r['sno'] . '枚目' : h($r['sheet']); ?></div>
        </details>
        <?php echo explorer_links($r['file']); ?>
      </td>
      <?php endif; ?>
      <?php if (!$LAYOUT && $IMG_ON): ?><td data-label="画像"><?php echo img_cell($r, $SETTINGS['image_tpl'] ?? ''); ?></td><?php endif; ?>
    </tr>
    <?php endforeach; ?>
  </table>
  <?php if ($pageCount > 1): ?><div><?php echo pager_html($q, $sortMode, $pageNow, $pageCount); ?></div><?php endif; ?>
  <?php elseif ($latestMode): ?>
  <div class="none">日時で最新<?php echo (int)$latestN; ?>件の条件に合う行はありませんでした<?php if ($latestPre !== ''): ?>（系列 <?php echo h($latestPre); ?>- で絞り込み中）<?php endif; ?>。</div>
  <?php else: ?>
  <div class="none">「<?php echo h($q); ?>」に一致する行は見つかりませんでした。<br>
  <span class="loc">数字の打ち間違い、対象フォルダ外のExcel、読み込むシート設定（現在：<?php echo h($SETTINGS['sheet_mode'] === 'index' ? $SETTINGS['sheet_index'] . '枚目' : ($SETTINGS['sheet_mode'] === 'name' ? '名前「' . $SETTINGS['sheet_name'] . '」を含む' : '全シート')); ?>）や検索列設定が違う場合はヒットしません。</span></div>
  <?php if ($imgOnly): ?>
  <div class="stats">画像のみ確認（品番コード <?php echo h($imgOnly['fields']['code']); ?>）：画像が存在すれば表示されます（無ければ自動で消えます）。</div>
  <div><?php echo img_cell($imgOnly, $SETTINGS['image_tpl'], true); ?></div>
  <?php endif; ?>
  <?php endif; ?>

  <?php if ($fileNameHits): ?>
  <div class="stats">ファイル名に「<?php echo h($q); ?>」を含むExcel：</div>
  <table>
    <?php foreach ($fileNameHits as $rel): ?>
    <tr><td class="file"><a href="?dl=<?php echo rawurlencode($rel); ?>"><?php echo h(basename($rel)); ?></a>
    <span class="loc">／ <?php echo h(dirname($rel) === '.' ? '（親フォルダ）' : dirname($rel)); ?></span><?php echo explorer_links($rel); ?></td></tr>
    <?php endforeach; ?>
  </table>
  <?php endif; ?>

  <?php if ($errors): ?>
  <div class="err"><b>読み込めなかったファイル</b><br>
  <?php foreach ($errors as $rel => $msg): ?>
    <?php echo h($rel); ?>：<?php echo h($msg); ?><br>
  <?php endforeach; ?>
  </div>
  <?php endif; ?>
  <?php endif; ?>
<?php endif; ?>

  <details class="settings" <?php echo isset($_GET['saved']) ? 'open' : ''; ?>>
    <summary>設定（シート・検索列・表示列）／索引の状態</summary>
    <form method="post" action="" id="settingsForm">
      <input type="hidden" name="action" value="save_settings">
      <div class="sgrid">
        <label>検索フォルダ</label>
        <input type="text" name="base_dir" value="<?php echo h($SETTINGS['base_dir']); ?>">
        <div class="note">Dockerでは通常 <code>/Work</code>（ボリュームで渡したフォルダ）。日本語フォルダ可。この配下の子フォルダも全て検索します。</div>

        <label>エクスプローラー用UNCパス</label>
        <input type="text" name="unc_prefix" value="<?php echo h($SETTINGS['unc_prefix'] ?? ''); ?>" placeholder="例: \\192.168.1.10\共有フォルダ\Excelフォルダ">
        <div class="note">検索フォルダに対応するWindows側の共有パス（UNC）。設定すると結果のExcel名に「エクスプローラーで選択」「パスをコピー」ボタンが出ます。ブラウザの仕様でWebページから直接エクスプローラーは開けないため、「エクスプローラーで選択」にはPC側へ1回だけ専用プロトコルの登録が必要です（リポジトリの <code>tools/ems-explorer/</code> に登録用ファイルと手順あり）。登録なしでも「パスをコピー」は使えます。</div>

        <label>1ページの表示件数</label>
        <input type="number" name="per_page" value="<?php echo (int)($SETTINGS['per_page'] ?? 100); ?>" min="10" max="1000" step="10" style="width:110px">
        <div class="note">検索結果がこの件数を超えたら、ページ送り（前へ／次へ・ページ番号）が出ます。初期値は100件。</div>

        <label>読み込むシート</label>
        <div>
          <select name="sheet_mode" style="width:auto">
            <option value="index" <?php echo $SETTINGS['sheet_mode'] === 'index' ? 'selected' : ''; ?>>何枚目かで指定</option>
            <option value="name" <?php echo $SETTINGS['sheet_mode'] === 'name' ? 'selected' : ''; ?>>シート名の一部で指定</option>
            <option value="all" <?php echo $SETTINGS['sheet_mode'] === 'all' ? 'selected' : ''; ?>>全シート</option>
          </select>
          <input type="number" name="sheet_index" value="<?php echo (int)$SETTINGS['sheet_index']; ?>" min="1" style="width:70px"> 枚目
          ／ 名前の一部：<input type="text" name="sheet_name" value="<?php echo h($SETTINGS['sheet_name']); ?>" style="width:160px" placeholder="例: 基準価格">
        </div>
        <div class="note">初期値は「1枚目」。シート名がファイルごとに変わる場合は「何枚目」が確実です。</div>

        <label>検索列（A〜Z）</label>
        <input type="text" name="search_cols" value="<?php echo h($SETTINGS['search_cols']); ?>" placeholder="例: N ／ A-Z ／ B,N,P（空欄＝見出しから自動判定）">
        <div class="note">入力した品番を、この列のセルから探します。セル内に「12345678+12345679」のように複数入っていても個別に照合します。</div>

        <label>表示列（最大10）</label>
        <input type="text" name="display_cols" value="<?php echo h($SETTINGS['display_cols']); ?>" placeholder="例: F,N,C,L,O（空欄＝標準表示）">
        <div class="note">結果表に出す列を列文字で指定します（最大10個）。見出し行がある列は見出し名で表示されます。</div>
        <label>表示レイアウト（JSON）</label>
        <textarea name="layout" rows="7" style="font-family:monospace;font-size:12.5px;padding:7px 9px;border:1px solid #bbb;border-radius:6px;width:100%;box-sizing:border-box"><?php echo h($SETTINGS['layout'] ?? ''); ?></textarea>
        <div class="note">結果表の列順と表示名をJSONで指定します（表示列より優先、最大15列）。key は price / code / name / group / sell / base_price / cost / spec / file、または {"col":"N","label":"好きな名前"} でシートの列を直接指定できます。空欄＝標準表示。<br>標準レイアウト：<code><?php echo h($LAYOUT_EXAMPLE); ?></code></div>
        <div class="note"><button type="button" class="edbtn" onclick="openLayoutEditor()">レイアウトを画面で編集（ポップアップ）</button> 並び替え・表示名の変更が画面でできます。</div>
        <label>画像URLテンプレート</label>
        <input type="text" name="image_tpl" value="<?php echo h($SETTINGS['image_tpl'] ?? ''); ?>" placeholder="例: https://hogehoge.com/gazou/{code}.JPG">
        <div class="note">結果に商品画像を表示します。{code}=品番コード、{price}=プライス品番、{name}=商品名、{group}=グループ に置換されます。未指定なら画像の枠自体を出しません。指定したのに画像が無い行は「ありません」と表示します。レイアウトの「画像」列でも使えます。</div>
        <label>ファイルの時期表示</label>
        <select name="show_age">
          <option value="0"<?php echo ($SETTINGS['show_age'] ?? '0') === '0' ? ' selected' : ''; ?>>表示しない</option>
          <option value="1"<?php echo ($SETTINGS['show_age'] ?? '0') === '1' ? ' selected' : ''; ?>>表示する</option>
        </select>
        <div class="note">商品名の下に、Excelファイルの更新日時から「2025年10月頃のファイル（約2ヶ月前）」のように時期を表示します。</div>
        <label>背景アニメーション</label>
        <select name="bg_mode">
          <option value="on"<?php echo $BG_MODE === 'on' ? ' selected' : ''; ?>>ON（標準の配色）</option>
          <option value="off"<?php echo $BG_MODE === 'off' ? ' selected' : ''; ?>>OFF</option>
          <option value="light"<?php echo $BG_MODE === 'light' ? ' selected' : ''; ?>>ライトテーマ</option>
          <option value="black"<?php echo $BG_MODE === 'black' ? ' selected' : ''; ?>>ブラックテーマ（画面も暗色・アニメは元の配色）</option>
        </select>
        <label>ノード数</label>
        <select name="bg_nodes">
          <option value="low"<?php echo $BG_NODES === 'low' ? ' selected' : ''; ?>>少ない（44）</option>
          <option value="mid"<?php echo $BG_NODES === 'mid' ? ' selected' : ''; ?>>中（88）</option>
          <option value="high"<?php echo $BG_NODES === 'high' ? ' selected' : ''; ?>>多い（160）</option>
        </select>
        <label>ノード表示</label>
        <select name="nodes_show">
          <option value="1"<?php echo ($SETTINGS['nodes_show'] ?? '1') === '1' ? ' selected' : ''; ?>>表示する</option>
          <option value="0"<?php echo ($SETTINGS['nodes_show'] ?? '1') === '0' ? ' selected' : ''; ?>>完全に非表示</option>
        </select>
        <div class="note">完全に非表示にすると、背景アニメーション自体を描画しません。</div>
      </div>
      <div class="sbtn">
        <button type="submit">設定を保存</button>
      </div>
    </form>
    <form method="post" action="" onsubmit="return confirm('索引を作り直します。次回検索時に全ファイルを読み直します。よろしいですか？');">
      <input type="hidden" name="action" value="rebuild">
      <div class="sbtn">
        <button type="submit" class="sub2">索引を作り直す</button>
      </div>
    </form>
    <div class="stats">
      索引の保存先：<?php echo h($INDEX_DIR); ?>（search_index_v2.json）<br>
      <?php if ($indexInfo): ?>
      現在の索引：Excel <?php echo (int)$indexInfo['files']; ?> ファイル ／ <?php echo (int)$indexInfo['rows']; ?> 行 ／ <?php echo number_format($indexInfo['size']); ?> バイト ／ 最終更新 <?php echo date('Y-m-d H:i', $indexInfo['mtime']); ?> ／ 全再構築 <?php echo $indexInfo['full_built'] ? date('Y-m-d H:i', $indexInfo['full_built']) : '未実施'; ?>（3時間ごとに初回検索で自動）
      <?php else: ?>
      索引はまだ作られていません（初回検索時に自動作成されます）。
      <?php endif; ?>
    </div>
    <div class="sbtn">
      <button type="button" class="sub2" onclick="openPerm()">権限チェック</button>
      <span class="note">フォルダの読み書き可否や /Index のマウント・書込状態をポップアップで確認できます。</span>
    </div>
  </details>
  <div style="text-align:right;color:#777;font-size:12.5px;margin-top:10px">
    Excel Multi-Sheet Search v<?php echo APP_VERSION; ?> ｜ <a href="#" onclick="openAbout();return false;">About</a>
  </div>
</div>
<div class="modal-bg" id="layoutModal">
  <div class="modal">
    <div style="display:flex;justify-content:space-between;align-items:center">
      <b>表示レイアウトの編集</b>
      <button type="button" class="edbtn" onclick="closeLayoutEditor()">閉じる</button>
    </div>
    <div style="color:#777;font-size:12px;margin:6px 0 10px">列の種類と表示名を設定し、↑↓で並び替えます。「決定」で保存して再読み込みします。</div>
    <div id="layoutRows"></div>
    <div style="margin-top:10px;display:flex;gap:8px;flex-wrap:wrap">
      <button type="button" class="edbtn" onclick="addLayoutRow()">＋ 列を追加</button>
      <button type="button" class="edbtn" onclick="resetLayout()">標準に戻す</button>
      <button type="button" class="edbtn" style="background:#1f6f43" onclick="applyLayout()">決定（保存して再読み込み）</button>
    </div>
  </div>
</div>
<script>
var LKEYS = <?php echo json_encode($KEY_LABELS, JSON_UNESCAPED_UNICODE | JSON_HEX_TAG | JSON_HEX_AMP); ?>;
var LSTATE = <?php echo json_encode($LAYOUT_EFFECTIVE, JSON_UNESCAPED_UNICODE | JSON_HEX_TAG | JSON_HEX_AMP); ?>;
function lesc(s){return String(s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');}
function renderLayoutRows(){
  var box = document.getElementById('layoutRows'); var html = '';
  LSTATE.forEach(function(e, i){
    var isCol = !e.key;
    html += '<div class="lrow">';
    html += '<select onchange="lsetType(' + i + ',this.value)">';
    Object.keys(LKEYS).forEach(function(k){
      html += '<option value="' + k + '"' + (e.key === k ? ' selected' : '') + '>' + lesc(LKEYS[k]) + '</option>';
    });
    html += '<option value="__col"' + (isCol ? ' selected' : '') + '>列を指定（A〜Z）</option>';
    html += '</select>';
    html += '<input type="text" style="width:52px" placeholder="列" value="' + lesc(e.col || '') + '"' + (isCol ? '' : ' disabled') + ' oninput="LSTATE[' + i + '].col=this.value">';
    html += '<input type="text" style="flex:1;min-width:130px" placeholder="表示名" value="' + lesc(e.label || '') + '" oninput="LSTATE[' + i + '].label=this.value">';
    html += '<button type="button" class="edbtn mv" onclick="lmove(' + i + ',-1)">↑</button>';
    html += '<button type="button" class="edbtn mv" onclick="lmove(' + i + ',1)">↓</button>';
    html += '<button type="button" class="edbtn mv" onclick="ldel(' + i + ')">✕</button>';
    html += '</div>';
  });
  box.innerHTML = html;
}
function lsetType(i, v){ if (v === '__col') { LSTATE[i].key = ''; } else { LSTATE[i].key = v; LSTATE[i].col = ''; } renderLayoutRows(); }
function lmove(i, d){ var j = i + d; if (j < 0 || j >= LSTATE.length) return; var t = LSTATE[i]; LSTATE[i] = LSTATE[j]; LSTATE[j] = t; renderLayoutRows(); }
function ldel(i){ LSTATE.splice(i, 1); renderLayoutRows(); }
function addLayoutRow(){ LSTATE.push({key:'name', col:'', label:''}); renderLayoutRows(); }
function openLayoutEditor(){ document.getElementById('layoutModal').style.display = 'block'; renderLayoutRows(); }
function closeLayoutEditor(){ document.getElementById('layoutModal').style.display = 'none'; }
function applyLayout(){
  var out = [];
  for (var i = 0; i < LSTATE.length; i++) {
    var e = LSTATE[i];
    if (e.key) { out.push({key: e.key, label: e.label || ''}); }
    else {
      var c = String(e.col || '').toUpperCase().trim();
      if (!/^[A-Z]{1,2}$/.test(c)) { alert('列の指定が正しくありません：' + (e.col || '（空）')); return; }
      out.push({col: c, label: e.label || ''});
    }
  }
  if (!out.length) { alert('列がありません'); return; }
  document.querySelector('textarea[name=layout]').value = JSON.stringify(out);
  document.getElementById('settingsForm').submit();
}
function resetLayout(){
  if (!confirm('レイアウトを標準に戻しますか？')) return;
  document.querySelector('textarea[name=layout]').value = '';
  document.getElementById('settingsForm').submit();
}
</script>
<div class="modal-bg" id="aboutModal">
  <div class="modal">
    <div style="display:flex;justify-content:space-between;align-items:center">
      <b>Excel Multi-Sheet Search</b>
      <button type="button" class="edbtn" onclick="closeAbout()">閉じる</button>
    </div>
    <p style="margin:10px 0">バージョン v<?php echo APP_VERSION; ?></p>
    <p>フォルダ内の Excel ファイル（.xlsx / .xlsm）を横断検索する Web ツールです。品番コードを入力すると、該当する行のプライス品番・商品名・価格などを一覧で表示します。</p>
    <ul style="margin:8px 0;padding-left:20px;line-height:1.7">
      <li>サブフォルダを含めて再帰検索（日本語フォルダ・ファイル名対応）</li>
      <li>索引（インデックス）方式で、2回目以降の検索が高速</li>
      <li>読み込むシート・検索列・表示列・表示レイアウト（列順と表示名）を設定可能</li>
      <li>Docker イメージで配布（Synology NAS / Linux で動作）</li>
    </ul>
    <p style="line-height:1.8">
      GitHub：<a href="https://github.com/Yakushi894/Excel_Multi-Sheet_Search" target="_blank" rel="noopener">Yakushi894/Excel_Multi-Sheet_Search</a><br>
      Docker Hub：<a href="https://hub.docker.com/r/yuichi894/excel-multi-sheet-search" target="_blank" rel="noopener">yuichi894/excel-multi-sheet-search</a>
    </p>
    <p style="color:#777;font-size:12.5px">License: MIT © Yakushi894</p>
  </div>
</div>
<script>
function openAbout(){ document.getElementById('aboutModal').style.display = 'block'; }
function closeAbout(){ document.getElementById('aboutModal').style.display = 'none'; }
</script>
<div class="modal-bg" id="permModal" onclick="if(event.target===this)closePerm()">
  <div class="modal">
    <?php echo $PERM_HTML; ?>
    <div style="margin-top:12px;text-align:right"><button type="button" class="edbtn" onclick="closePerm()">閉じる</button></div>
  </div>
</div>
<div class="modal-bg" id="imgModal" onclick="if(event.target.id!=='imgPopupImg')closeImgPopup()">
  <div style="text-align:center;padding:4vh 10px">
    <img id="imgPopupImg" src="" alt="" style="max-width:96vw;max-height:86vh;border-radius:8px;box-shadow:0 8px 30px rgba(0,0,0,.4)">
    <div style="margin-top:10px"><button type="button" class="edbtn" onclick="closeImgPopup()">閉じる</button></div>
  </div>
</div>
<script>
function openPerm(){ document.getElementById('permModal').style.display = 'block'; }
function closePerm(){ document.getElementById('permModal').style.display = 'none'; }
function openImgPopup(src){ document.getElementById('imgPopupImg').src = src; document.getElementById('imgModal').style.display = 'block'; }
function closeImgPopup(){ document.getElementById('imgModal').style.display = 'none'; document.getElementById('imgPopupImg').src = ''; }
// こだわり条件を一括クリアして再検索
function clearFilters(btn){
  var f = btn.form;
  ['ffrom','fto','fpre','fmin','fmax'].forEach(function(n){ if (f.elements[n]) f.elements[n].value = ''; });
  if (f.elements['famt']) f.elements['famt'].selectedIndex = 0;
  f.submit();
}
// 日付欄は枠のどこをクリックしてもカレンダーを開く（年/月/日の部分が青反転するだけで止めない）
document.querySelectorAll('input[type="date"]').forEach(function(el){
  el.addEventListener('click', function(){ try { el.showPicker(); } catch(e) {} });
});
</script>
</body>
</html>
