<?php
/* Datos de eventos capturados desde el Panel de Staff (sin Excel).
   GET  eventos.php            -> resumen público de cada evento capturado (nombre, sedes, fechas, avance)
   GET  eventos.php?p=SLUG     -> página pública del evento (info + itinerarios cifrados por nombre)
   GET  eventos.php?e=SLUG     -> detalle CIFRADO en el navegador con la contraseña de Staff (este servidor no ve los datos en claro)
   POST eventos.php            -> guarda {slug, res, enc} (o {slug, borrar:1} para eliminar); requiere la contraseña de Staff en X-Key (aquí solo su huella SHA-256)
   Se guarda en _live/eventos/ (carpeta bloqueada al público) y conserva 20 versiones por evento. */
header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-store');
header('X-Robots-Tag: noindex, nofollow');

const PUB_KEY_HASH_COM = '7254478b8b44412ebb7f8748968f98f338154d2f3c23e71fc2dcf2e54df2ca3a';
const PUB_KEY_HASH_NET = 'a994f918cf20258c7b6b8c94f533ff538d525d3b0b2403d749fb96d080747382'; /* el .net tiene su propia contraseña de Staff (aquí solo su huella) */
function out($code, $data) { http_response_code($code); echo json_encode($data, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES); exit; }

require __DIR__ . '/live_dir.php';
if (!dom_ok()) out(403, ['error' => 'Disponible solo en manifiestodevuelos.com y manifiestodevuelos.net']);
$dir = live_dir() . '/' . eventos_sub(); /* cada dominio con sus propios eventos */
$keyHash = dom_key() === 'net' ? PUB_KEY_HASH_NET : PUB_KEY_HASH_COM; /* contraseña de Staff de este dominio */
if (!is_dir("$dir/hist")) @mkdir("$dir/hist", 0750, true);
$okSlug = fn($s) => is_string($s) && preg_match('/^[A-Za-z0-9-]{2,40}$/', $s);
/* el link por ruta puede escribirse con otras mayúsculas (/lilly2027 = /Lilly2027): se busca el evento sin distinguirlas */
$canon = function ($s) use ($dir, $okSlug) { if (!$okSlug($s) || file_exists("$dir/$s.json")) return $s;
  foreach (glob("$dir/*.json") ?: [] as $f) { $b = basename($f, '.json'); if (strcasecmp($b, $s) === 0) return $b; } return $s; };

if (($_SERVER['REQUEST_METHOD'] ?? '') === 'GET') {
  if (isset($_GET['e'])) {
    $s = $canon($_GET['e']);
    if (!$okSlug($s) || !file_exists("$dir/$s.json")) out(404, ['error' => 'Evento no encontrado']);
    $j = json_decode(@file_get_contents("$dir/$s.json"), true);
    out(200, ['slug' => $s, 'enc' => $j['enc'] ?? null, 'rev' => $j['rev'] ?? 0]);
  }
  if (isset($_GET['p'])) { /* página pública del evento: información general + itinerarios cifrados por nombre */
    $s = $canon($_GET['p']);
    if (!$okSlug($s) || !file_exists("$dir/$s.json")) out(404, ['error' => 'Evento no encontrado']);
    $j = json_decode(@file_get_contents("$dir/$s.json"), true);
    if (empty($j['pub'])) out(404, ['error' => 'Este evento aún no está publicado']);
    $pub = $j['pub']; $pub['sub'] = [];
    foreach (glob("$dir/*.json") ?: [] as $g) { $h = json_decode(@file_get_contents($g), true); /* eventos paralelos: se buscan en la misma página */
      if (($h['res']['padre'] ?? '') === $s && !empty($h['pub']['g'])) { $pub['sub'][$h['slug']] = $h['pub']['info'] ?? []; $pub['g'] = array_merge($pub['g'], $h['pub']['g']); } }
    out(200, ['slug' => $s, 'res' => $j['res'] ?? [], 'pub' => $pub]);
  }
  $L = [];
  foreach (glob("$dir/*.json") ?: [] as $f) { $j = json_decode(@file_get_contents($f), true); if (is_array($j) && isset($j['res'])) $L[] = $j['res'] + ['slug' => $j['slug'], 'rev' => $j['rev'] ?? 0]; }
  out(200, ['eventos' => $L]);
}
if (($_SERVER['REQUEST_METHOD'] ?? '') !== 'POST') out(405, ['error' => 'Método no permitido']);

$k = strtolower(trim($_SERVER['HTTP_X_KEY'] ?? ''));
if ($k === '' || !hash_equals($keyHash, hash('sha256', $k))) { sleep(2); out(403, ['error' => 'Contraseña incorrecta']); }
$raw = file_get_contents('php://input');
if ($raw === false || strlen($raw) > 2 * 1024 * 1024) out(413, ['error' => 'Datos demasiado grandes']);
$d = json_decode($raw, true);
if (!is_array($d) || !$okSlug($d['slug'] ?? null)) out(400, ['error' => 'Dirección del evento inválida']);
/* Eliminar: se borra del servidor por completo (evento, itinerarios publicados y versiones anteriores) */
/* Grupos fijos de un evento en curso (p. ej. KickOff2027-Promotores): no se borran sus invitados, solo se ocultan del Panel,
   de la página de invitados, de Telemarketing y del reporte; se pueden restaurar */
if ((!empty($d['borrar']) && !empty($d['fijo'])) || !empty($d['restaurar'])) {
  if (!preg_match('/^[A-Za-z0-9]+-[A-Za-z0-9]+$/', $d['slug'])) out(400, ['error' => 'Grupo inválido']);
  $f = "$dir/{$d['slug']}.json"; $lk = @fopen("$dir/.lock", 'c'); if ($lk) flock($lk, LOCK_EX);
  $doc = file_exists($f) ? json_decode(@file_get_contents($f), true) : null;
  if (!is_array($doc)) { if (!empty($d['restaurar'])) out(200, ['ok' => 1]); $doc = ['slug' => $d['slug'], 'rev' => 0, 'res' => ['n' => mb_substr((string)($d['n'] ?? ''), 0, 80), 'fin' => '', 'sedes' => [], 'padre' => explode('-', $d['slug'])[0], 'av' => 0, 'inv' => 0], 'enc' => null]; }
  else @copy($f, "$dir/hist/{$d['slug']}-" . date('Ymd-His') . '.json');
  $doc['res']['oculto'] = empty($d['restaurar']) ? 1 : 0; $doc['res']['act'] = date('c'); $doc['rev'] = (int)($doc['rev'] ?? 0) + 1;
  if (@file_put_contents($f, json_encode($doc, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES)) === false) out(500, ['error' => 'No se pudo guardar en el servidor']);
  out(200, ['ok' => 1, 'oculto' => $doc['res']['oculto'], 'rev' => $doc['rev']]);
}
if (!empty($d['borrar'])) {
  $f = "$dir/{$d['slug']}.json";
  if (!file_exists($f)) out(404, ['error' => 'El evento ya no existe']);
  foreach (glob("$dir/*.json") ?: [] as $g) { $j = json_decode(@file_get_contents($g), true); if (($j['res']['padre'] ?? '') === $d['slug']) out(409, ['error' => 'Tiene eventos paralelos; elimínalos primero']); }
  /* Eliminación definitiva: se borra el evento y todas sus versiones anteriores; no queda copia en el servidor */
  if (!@unlink($f)) out(500, ['error' => 'No se pudo eliminar en el servidor']);
  foreach (array_merge(glob("$dir/hist/{$d['slug']}-[0-9]*.json") ?: [], glob("$dir/hist/*-borrado-*.json") ?: []) as $h) @unlink($h); /* incluye copias de eliminaciones anteriores */
  out(200, ['ok' => 1, 'borrado' => $d['slug']]);
}
$e = $d['enc'] ?? null;
if (!is_array($e) || !isset($e['s'], $e['i'], $e['c']) || !is_string($e['c'])) out(400, ['error' => 'Falta el bloque cifrado']);
/* resumen público: solo textos cortos */
$r = is_array($d['res'] ?? null) ? $d['res'] : [];
$txt = fn($v, $n = 140) => mb_substr(trim((string)$v), 0, $n);
$sed = [];
foreach (array_slice(is_array($r['sedes'] ?? null) ? $r['sedes'] : [], 0, 6) as $x) if (is_array($x)) $sed[] = [$txt($x[0] ?? '', 40), $txt($x[1] ?? '')];
$res = ['n' => $txt($r['n'] ?? '', 80), 'fin' => preg_match('/^\d{4}-\d{2}-\d{2}$/', $r['fin'] ?? '') ? $r['fin'] : '', 'sedes' => $sed,
  'padre' => (is_string($r['padre'] ?? null) && preg_match('/^[A-Za-z0-9-]{2,40}$/', $r['padre'])) ? $r['padre'] : '',
  'av' => max(0, min(5, (int)($r['av'] ?? 0))), 'inv' => max(0, min(5000, (int)($r['inv'] ?? 0))), 'act' => date('c')];
if (file_exists("$dir/{$d['slug']}.json")) { $prev = json_decode(@file_get_contents("$dir/{$d['slug']}.json"), true); if (!empty($prev['res']['oculto'])) $res['oculto'] = 1; } /* sigue oculto aunque se edite */

$f = "$dir/{$d['slug']}.json";
$lk = @fopen("$dir/.lock", 'c');
if (!$lk || !flock($lk, LOCK_EX)) out(503, ['error' => 'El servidor está ocupado, intenta de nuevo']);
$cur = file_exists($f) ? (int)(json_decode(@file_get_contents($f), true)['rev'] ?? 0) : 0;
$base = $_SERVER['HTTP_X_BASE_REV'] ?? '';
if ($base !== '' && (int)$base !== $cur) out(409, ['error' => 'Alguien más guardó cambios en este evento', 'conflicto' => 1, 'rev' => $cur]);
if (file_exists($f)) {
  @copy($f, "$dir/hist/{$d['slug']}-" . date('Ymd-His') . '.json');
  $h = glob("$dir/hist/{$d['slug']}-*.json"); sort($h); while (count($h) > 20) @unlink(array_shift($h));
}
$tmp = "$f.tmp" . getmypid();
$doc = ['slug' => $d['slug'], 'rev' => $cur + 1, 'res' => $res, 'enc' => $e];
/* pub: información pública del evento e itinerarios cifrados por nombre; si no se envía, se conserva la anterior */
$pub = $d['pub'] ?? null;
if (is_array($pub) && isset($pub['info'], $pub['g']) && is_array($pub['g']) && count($pub['g']) <= 3000 && strlen(json_encode($pub)) < 1500000) $doc['pub'] = $pub;
elseif (file_exists($f)) { $old = json_decode(@file_get_contents($f), true); if (!empty($old['pub'])) $doc['pub'] = $old['pub']; }
if (@file_put_contents($tmp, json_encode($doc, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES)) === false || !@rename($tmp, $f)) out(500, ['error' => 'No se pudo guardar en el servidor']);
out(200, ['ok' => 1, 'rev' => $doc['rev']]);
