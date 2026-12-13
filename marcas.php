<?php
/* Marcas de Check-in / No show (Llegadas, Salidas y Concentrado) compartidas entre todos los dispositivos.
   GET  marcas.php?k=CLAVE      -> {marks:{lle:{}, sal:{}}}
   POST marcas.php {k, op:'set', t:'lle'|'sal', n, s:'ok'|'ns'|''} o {k, op:'clear', t}
   La clave k es una huella (SHA-256) que el navegador calcula con la contraseña de Staff: sin la contraseña no se pueden leer ni cambiar.
   Se guarda fuera de la carpeta pública (live_dir), así no se borra al redistribuir. */
header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store');
header('X-Robots-Tag: noindex, nofollow');
function out($c, $d) { http_response_code($c); echo json_encode($d, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES); exit; }
require __DIR__ . '/live_dir.php';
$dir = live_dir() . '/marcas'; if (!is_dir($dir)) @mkdir($dir, 0750, true);
$post = ($_SERVER['REQUEST_METHOD'] ?? '') === 'POST';
$b = $post ? json_decode(file_get_contents('php://input') ?: '', true) : $_GET;
$k = is_array($b) ? (string)($b['k'] ?? '') : '';
if (!preg_match('/^[a-f0-9]{64}$/', $k)) out(400, ['error' => 'Clave inválida']);
$f = "$dir/$k.json";
$lee = function () use ($f) { $j = file_exists($f) ? json_decode(@file_get_contents($f), true) : null; $m = is_array($j) ? $j : [];
  foreach (['lle', 'sal'] as $t) if (!isset($m[$t]) || !is_array($m[$t])) $m[$t] = []; return $m; };
if (!$post) out(200, ['marks' => $lee()]);
$t = $b['t'] ?? ''; if (!in_array($t, ['lle', 'sal'], true)) out(400, ['error' => 'Sección inválida']);
$lk = @fopen("$f.lock", 'c'); if (!$lk || !flock($lk, LOCK_EX)) out(503, ['error' => 'Ocupado, intenta de nuevo']);
$m = $lee();
if (($b['op'] ?? '') === 'clear') $m[$t] = [];
elseif (($b['op'] ?? '') === 'set') {
  $n = mb_substr((string)($b['n'] ?? ''), 0, 200); $s = (string)($b['s'] ?? '');
  if ($n === '') out(400, ['error' => 'Falta el nombre']);
  if (in_array($s, ['ok', 'ns'], true)) $m[$t][$n] = $s; else unset($m[$t][$n]);
} else out(400, ['error' => 'Operación inválida']);
if (count($m['lle']) + count($m['sal']) > 5000) out(413, ['error' => 'Demasiadas marcas']);
$tmp = "$f.tmp" . getmypid();
if (@file_put_contents($tmp, json_encode($m, JSON_UNESCAPED_UNICODE)) === false || !@rename($tmp, $f)) out(500, ['error' => 'No se pudo guardar']);
out(200, ['marks' => $m]);
