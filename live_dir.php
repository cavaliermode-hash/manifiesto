<?php
/* Carpeta donde se guarda lo que el Staff publica desde la web (editor, "Actualizar desde Excel", eventos capturados).
   Va FUERA de la carpeta pública (un nivel arriba), para que Hostinger no la borre al redistribuir desde Git.
   Si no se puede crear ahí, usa _live dentro del sitio (bloqueada al público). La primera vez copia lo que hubiera en _live. */
if (count(get_included_files()) === 1) { http_response_code(404); exit; }
function live_rev($p) { if (!file_exists($p)) return 0; $j = json_decode(@file_get_contents($p), true); return is_array($j) ? (int)($j['rev'] ?? 0) : 0; }
function live_dir() {
  static $d = null; if ($d !== null) return $d;
  $old = __DIR__ . '/_live'; $out = dirname(__DIR__) . '/manifiesto_live';
  if ((is_dir($out) || @mkdir($out, 0750, true)) && is_writable($out)) {
    /* migración: trae de _live lo que sea más reciente */
    if (is_dir($old)) {
      if (live_rev("$old/com.json") > live_rev("$out/com.json")) @copy("$old/com.json", "$out/com.json");
      if (is_dir("$old/eventos")) { if (!is_dir("$out/eventos")) @mkdir("$out/eventos", 0750, true);
        foreach (glob("$old/eventos/*.json") ?: [] as $f) { $t = "$out/eventos/" . basename($f); if (live_rev($f) > live_rev($t)) @copy($f, $t); } }
    }
    return $d = $out;
  }
  if (!is_dir($old)) @mkdir($old, 0750, true);
  if (!file_exists("$old/.htaccess")) @file_put_contents("$old/.htaccess", "Require all denied\nDeny from all\n");
  return $d = $old;
}
