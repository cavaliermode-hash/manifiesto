<?php
/* Carpeta donde se guarda lo que el Staff publica desde la web (editor, "Actualizar desde Excel", eventos capturados).
   Va FUERA de la carpeta pública (un nivel arriba), para que Hostinger no la borre al redistribuir desde Git.
   Si no se puede crear ahí, usa _live dentro del sitio (bloqueada al público). La primera vez copia lo que hubiera en _live. */
if (count(get_included_files()) === 1) { http_response_code(404); exit; }
/* Dominio que atiende esta petición: cada dominio guarda y sirve su propia información con el mismo sistema. */
function dom_key() { $h = strtolower(preg_replace('/:\d+$/', '', $_SERVER['HTTP_HOST'] ?? '')); return preg_match('/(^|\.)manifiestodevuelos\.net$/', $h) ? 'net' : 'com'; }
function dom_ok() { $h = strtolower(preg_replace('/:\d+$/', '', $_SERVER['HTTP_HOST'] ?? '')); return preg_match('/(^|\.)manifiestodevuelos\.(com|net)$/', $h) || in_array($h, ['localhost', '127.0.0.1'], true); }
/* Datos del evento de cada dominio en el repositorio: .com en eventos/com/, .net en eventos/net/ (si aún no existe, el data.json de la raíz). */
function repo_data() { $d = dom_key(); $p = __DIR__ . "/eventos/$d/data.json"; return ($d === 'net' && !file_exists($p)) ? __DIR__ . '/data.json' : $p; }
/* Carpeta de eventos capturados desde el Panel: la del .com se queda como estaba (eventos); el .net usa eventos-net. */
function eventos_sub() { return dom_key() === 'net' ? 'eventos-net' : 'eventos'; }
function live_rev($p) { if (!file_exists($p)) return 0; $j = json_decode(@file_get_contents($p), true); return is_array($j) ? (int)($j['rev'] ?? 0) : 0; }
function live_dir() {
  static $d = null; if ($d !== null) return $d;
  $old = __DIR__ . '/_live'; $out = dirname(__DIR__) . '/manifiesto_live';
  if ((is_dir($out) || @mkdir($out, 0750, true)) && is_writable($out)) {
    /* migración: trae de _live lo que sea más reciente */
    if (is_dir($old)) {
      foreach (["com.json", "net.json"] as $j) if (live_rev("$old/$j") > live_rev("$out/$j")) @copy("$old/$j", "$out/$j");
      foreach (["eventos", "eventos-net"] as $e) if (is_dir("$old/$e")) { if (!is_dir("$out/$e")) @mkdir("$out/$e", 0750, true);
        foreach (glob("$old/$e/*.json") ?: [] as $f) { $t = "$out/$e/" . basename($f); if (live_rev($f) > live_rev($t)) @copy($f, $t); } }
    }
    return $d = $out;
  }
  if (!is_dir($old)) @mkdir($old, 0750, true);
  if (!file_exists("$old/.htaccess")) @file_put_contents("$old/.htaccess", "Require all denied\nDeny from all\n");
  return $d = $old;
}
