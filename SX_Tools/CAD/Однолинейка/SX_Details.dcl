sxdt_main : dialog {
  label = "“иповой узел схемы";
  : popup_list { key = "kind"; label = "”зел"; width = 64; }
  : row {
    : boxed_column {
      label = "Ёскиз";
      : image { key = "pic"; width = 33; height = 16; color = 0; fixed_width = true; fixed_height = true; }
    }
    : boxed_column {
      label = "ќбозначени€ и параметры";
      : row { : text { key = "l0"; width = 21; } : edit_box { key = "v0"; edit_width = 19; } }
      : row { : text { key = "l1"; width = 21; } : edit_box { key = "v1"; edit_width = 19; } }
      : row { : text { key = "l2"; width = 21; } : edit_box { key = "v2"; edit_width = 19; } }
      : row { : text { key = "l3"; width = 21; } : edit_box { key = "v3"; edit_width = 19; } }
      : row { : text { key = "l4"; width = 21; } : edit_box { key = "v4"; edit_width = 19; } }
      : row { : text { key = "l5"; width = 21; } : edit_box { key = "v5"; edit_width = 19; } }
      : row { : text { key = "l6"; width = 21; } : edit_box { key = "v6"; edit_width = 19; } }
      : row { : text { key = "l7"; width = 21; } : edit_box { key = "v7"; edit_width = 19; } }
      : row { : text { key = "l8"; width = 21; } : edit_box { key = "v8"; edit_width = 19; } }
      : row { : text { key = "l9"; width = 21; } : edit_box { key = "v9"; edit_width = 19; } }
    }
  }
  : text { key = "tip"; width = 76; }
  : text { label = "ѕустые пол€ останутс€ без подписи. »зменить атрибуты можно двойным щелчком."; }
  ok_cancel;
}
