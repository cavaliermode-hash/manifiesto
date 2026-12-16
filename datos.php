<?php
/* data.json de cada dominio (.com y .net, cada uno con su propia información): sirve la versión más reciente entre la del
   repositorio (eventos/com/data.json o eventos/net/data.json) y la publicada desde /staff con "Actualizar desde Excel"
   (com.json / net.json en la carpeta de datos), comparando su número de revisión. */
header('Content-Type: application/json; charset=utf-8');
header('Cache-Control: no-cache');
header('X-Robots-Tag: noindex, nofollow');
require __DIR__ . '/live_dir.php';
$dom = dom_key();
$repo = repo_data();
$live = live_dir() . "/$dom.json";
if (live_rev(__DIR__ . "/_live/$dom.json") > live_rev($live)) $live = __DIR__ . "/_live/$dom.json";
$r = @file_get_contents($repo);
$l = file_exists($live) ? @file_get_contents($live) : false;
if ($r === false && $l === false) { /* dominio sin eventos publicados todavía (el .net arranca vacío, independiente del .com) */
  $a = json_decode(@file_get_contents(__DIR__ . '/eventos/com/data.json'), true);
  echo json_encode(['vacio' => 1, 'app' => $a['app'] ?? 0, 'evento' => '', 'actualizado' => ''], JSON_UNESCAPED_UNICODE); exit;
}
if ($r === false) { echo $l; exit; }
if ($l !== false) {
  $jr = json_decode($r, true); $jl = json_decode($l, true);
  if (is_array($jl) && ((int)($jl['rev'] ?? 0)) > ((int)($jr['rev'] ?? 0))) {
    if (isset($jr['app'])) $jl['app'] = $jr['app']; /* la versión de la página la marca el repositorio */
    echo json_encode($jl, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES); exit;
  }
}
echo $r;
