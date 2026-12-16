<?php
/* Respuestas de los invitados desde su reserva (Kick Off 2027 / ConoceMet).
   - No se guarda el nombre: solo el identificador cifrado del invitado (el mismo de data.json), su respuesta y su comentario.
   - Cada dominio guarda sus respuestas por separado (.com / .net) en _resp/, carpeta bloqueada al público.
   - El Staff lee la lista completa con una llave derivada de su contraseña (aquí solo está su huella SHA-256). */
header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store');
header('X-Robots-Tag: noindex, nofollow');

const STAFF_KEY_HASH_COM = '4684b1298abc6d74b83862900aa926868b5381fe059b7b06e1dfd3874a27c94f';
const STAFF_KEY_HASH_NET = '9d520202863644bcddfcfb8229c1c924636063c953a1fa985c441dd67b8ec1b1'; /* llave de Staff del .net (solo su huella) */
$host = strtolower($_SERVER['HTTP_HOST'] ?? '');
$dom = preg_match('/(^|\.)manifiestodevuelos\.com$/', $host) ? 'com' : 'net';
$dir = __DIR__ . '/_resp';
if (!is_dir($dir)) { @mkdir($dir, 0750, true); }
if (!file_exists("$dir/.htaccess")) { @file_put_contents("$dir/.htaccess", "Require all denied\nDeny from all\n"); }
$file = "$dir/$dom.json";

function out($code, $data) { http_response_code($code); echo json_encode($data, JSON_UNESCAPED_UNICODE); exit; }
function leer($file) { if (!file_exists($file)) return []; $j = json_decode(@file_get_contents($file), true); return is_array($j) ? $j : []; }
function staff_ok() { global $dom; $k = $_SERVER['HTTP_X_KEY'] ?? ''; return $k !== '' && hash_equals($dom === 'net' ? STAFF_KEY_HASH_NET : STAFF_KEY_HASH_COM, hash('sha256', $k)); }
function existe_id($id, $dom) { /* el identificador debe pertenecer a un invitado publicado en ese dominio */
  require_once __DIR__ . '/live_dir.php';
  $ps = [repo_data(), __DIR__ . "/_live/$dom.json", live_dir() . "/$dom.json"];
  foreach ($ps as $p) { $d = json_decode(@file_get_contents($p), true); if (is_array($d) && isset($d['pub'][$id])) return true; }
  return false; }

if (isset($_GET['ping'])) out(200, ['ok' => 1, 'php' => PHP_VERSION, 'dom' => $dom]);
/* versión de las respuestas (para que Staff detecte cambios sin descargar la lista) */
if (isset($_GET['v'])) { clearstatcache(); out(200, ['v' => file_exists($file) ? filemtime($file) . '-' . filesize($file) : '0']); }

$m = $_SERVER['REQUEST_METHOD'];
if ($m === 'GET') {
  if (isset($_GET['all'])) { if (!staff_ok()) out(403, ['error' => 'llave']); out(200, ['r' => leer($file)]); }
  $id = $_GET['id'] ?? ''; $ev = $_GET['ev'] ?? '';
  if (!preg_match('/^[a-f0-9]{32}$/', $id) || !preg_match('/^[a-z]{3,20}$/', $ev)) out(400, ['error' => 'datos']);
  $all = leer($file); $r = $all["$id|$ev"] ?? null;
  out(200, $r ? ['op' => $r['op'], 'c' => $r['c'], 'ts' => $r['ts']] : new stdClass());
}
if ($m !== 'POST') out(405, ['error' => 'metodo']);

$in = json_decode(file_get_contents('php://input'), true);
if (!is_array($in)) out(400, ['error' => 'datos']);

/* Staff: borrar una respuesta (pruebas o respuestas por error) */
if (isset($in['del'])) {
  if (!staff_ok()) out(403, ['error' => 'llave']);
  $k = (string)$in['del'];
  $fh = fopen($file, 'c+'); flock($fh, LOCK_EX); $all = json_decode(stream_get_contents($fh), true) ?: [];
  unset($all[$k]);
  ftruncate($fh, 0); rewind($fh); fwrite($fh, json_encode($all, JSON_UNESCAPED_UNICODE)); fflush($fh); flock($fh, LOCK_UN); fclose($fh);
  out(200, ['ok' => 1]);
}
/* Staff: marcar atendido / pendiente */
if (isset($in['att'])) {
  if (!staff_ok()) out(403, ['error' => 'llave']);
  $k = (string)($in['k'] ?? '');
  $fh = fopen($file, 'c+'); flock($fh, LOCK_EX); $all = json_decode(stream_get_contents($fh), true) ?: [];
  if (isset($all[$k])) { $all[$k]['at'] = $in['att'] ? time() * 1000 : 0; }
  ftruncate($fh, 0); rewind($fh); fwrite($fh, json_encode($all, JSON_UNESCAPED_UNICODE)); fflush($fh); flock($fh, LOCK_UN); fclose($fh);
  out(200, ['ok' => 1]);
}

$id = (string)($in['id'] ?? ''); $ev = (string)($in['ev'] ?? ''); $t = (string)($in['t'] ?? ''); $op = (string)($in['op'] ?? '');
$c = trim(mb_substr((string)($in['c'] ?? ''), 0, 600));
if (!preg_match('/^[a-f0-9]{32}$/', $id) || !preg_match('/^[a-z]{3,20}$/', $ev)
  || !in_array($t, ['vue', 'ter', 'loc'], true) || !in_array($op, ['acepto', 'cambio', 'coment', 'no'], true)) out(400, ['error' => 'datos']);
if (!existe_id($id, $dom)) out(404, ['error' => 'invitado']);

$k = "$id|$ev"; $now = time() * 1000;
$fh = fopen($file, 'c+'); flock($fh, LOCK_EX); $all = json_decode(stream_get_contents($fh), true) ?: [];
$prev = $all[$k] ?? null; $hist = $prev['h'] ?? [];
if ($prev) { $hist[] = ['op' => $prev['op'], 'c' => $prev['c'], 'ts' => $prev['ts']]; $hist = array_slice($hist, -10); }
$all[$k] = ['id' => $id, 'ev' => $ev, 't' => $t, 'op' => $op, 'c' => $c, 'ts' => $now, 'at' => 0, 'h' => $hist];
ftruncate($fh, 0); rewind($fh); fwrite($fh, json_encode($all, JSON_UNESCAPED_UNICODE)); fflush($fh); flock($fh, LOCK_UN); fclose($fh);
out(200, ['ok' => 1, 'ts' => $now]);
