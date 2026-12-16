<?php
/* Publicación desde /staff del .com y del .net (cada dominio con su propia información) ("Actualizar desde Excel").
   - Recibe data.json ya cifrado en el navegador (este servidor nunca ve los datos en claro).
   - Solo acepta la contraseña del Staff del .com (aquí solo está su huella SHA-256).
   - Guarda en _live/com.json (carpeta bloqueada al público y fuera del repositorio, así no se borra al redistribuir)
     y conserva las últimas 30 versiones en _live/hist/. datos.php sirve la versión más reciente. */
header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store');
header('X-Robots-Tag: noindex, nofollow');

const PUB_KEY_HASH_COM = '7254478b8b44412ebb7f8748968f98f338154d2f3c23e71fc2dcf2e54df2ca3a';
const PUB_KEY_HASH_NET = 'a994f918cf20258c7b6b8c94f533ff538d525d3b0b2403d749fb96d080747382'; /* el .net tiene su propia contraseña de Staff (aquí solo su huella) */
function out($code, $data) { http_response_code($code); echo json_encode($data, JSON_UNESCAPED_UNICODE); exit; }

require __DIR__ . '/live_dir.php';
if (!dom_ok()) out(403, ['error' => 'Disponible solo en manifiestodevuelos.com y manifiestodevuelos.net']);
$dom = dom_key(); /* cada dominio publica y guarda su propia información */
$keyHash = $dom === 'net' ? PUB_KEY_HASH_NET : PUB_KEY_HASH_COM;
if (($_SERVER['REQUEST_METHOD'] ?? '') !== 'POST') out(405, ['error' => 'Método no permitido']);

$k = strtolower(trim($_SERVER['HTTP_X_KEY'] ?? ''));
if ($k === '' || !hash_equals($keyHash, hash('sha256', $k))) { sleep(2); out(403, ['error' => 'Contraseña incorrecta']); }

$raw = file_get_contents('php://input');
if ($raw === false || strlen($raw) < 100) out(400, ['error' => 'Datos vacíos']);
if (strlen($raw) > 6 * 1024 * 1024) out(413, ['error' => 'Datos demasiado grandes']);
$d = json_decode($raw, true);
if (!is_array($d)) out(400, ['error' => 'Formato inválido']);

/* validación de forma: solo bloques cifrados y metadatos */
$blob = function ($b) { return is_array($b) && isset($b['s'], $b['i'], $b['c']) && is_string($b['c']); };
foreach (['tel', 'rep', 'repc', 'tel_s', 'rep_s'] as $c) if (!$blob($d[$c] ?? null)) out(400, ['error' => "Falta el bloque cifrado $c"]);
if (!is_array($d['pub'] ?? null) || count($d['pub']) < 1 || count($d['pub']) > 2000) out(400, ['error' => 'Lista de invitados inválida']);
foreach ($d['pub'] as $id => $b) if (!preg_match('/^[0-9a-f]{32}$/', $id) || !$blob($b)) out(400, ['error' => 'Invitado inválido']);
if (!is_int($d['rev'] ?? null) || !is_string($d['actualizado'] ?? null)) out(400, ['error' => 'Faltan metadatos']);
$ok = ['actualizado', 'app', 'evento', 'tel', 'rep', 'pub', 'repc', 'tel_s', 'rep_s', 'rev', 'via'];
foreach (array_keys($d) as $c) if (!in_array($c, $ok, true)) unset($d[$c]);

$dir = live_dir(); /* fuera de la carpeta pública: no se borra al redistribuir */
if (!is_dir("$dir/hist")) @mkdir("$dir/hist", 0750, true);
$f = "$dir/$dom.json";
/* candado: un guardado a la vez; y solo se acepta si se armó sobre la versión vigente (si no, 409 y el navegador vuelve a leer y combina) */
$lk = @fopen("$dir/.lock", 'c');
if (!$lk || !flock($lk, LOCK_EX)) out(503, ['error' => 'El servidor está ocupado, intenta de nuevo']);
$revDe = function ($p) { if (!file_exists($p)) return 0; $j = json_decode(@file_get_contents($p), true); return is_array($j) ? (int)($j['rev'] ?? 0) : 0; };
$cur = max($revDe($f), $revDe(__DIR__ . "/_live/$dom.json"), $revDe(repo_data()));
$base = $_SERVER['HTTP_X_BASE_REV'] ?? '';
if ($base !== '' && (int)$base !== $cur) out(409, ['error' => 'Alguien más guardó cambios mientras trabajabas', 'conflicto' => 1, 'rev' => $cur]);
if ($d['rev'] <= $cur) $d['rev'] = $cur + 1;
if (file_exists($f)) {
  @copy($f, "$dir/hist/$dom-" . date('Ymd-His') . '.json');
  $h = glob("$dir/hist/$dom-*.json"); sort($h); while (count($h) > 30) @unlink(array_shift($h));
}
$tmp = "$f.tmp" . getmypid();
if (@file_put_contents($tmp, json_encode($d, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES)) === false || !@rename($tmp, $f)) out(500, ['error' => 'No se pudo guardar en el servidor']);
out(200, ['ok' => 1, 'rev' => $d['rev'], 'actualizado' => $d['actualizado'], 'invitados' => count($d['pub'])]);
