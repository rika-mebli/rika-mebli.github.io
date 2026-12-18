<#
  Synthetic catalogue codes shared by build-prom.ps1 (VAYS) and build-own.ps1 (her tables / mirrors).
  Requirements: https://synthetic.ua/pages/seller/xmlreq
  Codes come from her seller cabinet: my.synthetic.ua > Імпорт та синхронізація > Правила синхронізації.

  On 2026-11-27 most furniture categories had only placeholder product types (quality AVERAGE, the cabinet
  says "Типи товарів для цієї категорії не налаштовані"). Setup requests were sent from her cabinet
  (tickets RA00083100-RA00083110 + shoe cabinets). When Synthetic sets up proper types, put the new PTD codes here.
#>
$SyNs = 'http://base.synthetic.ua/ns/1.0'
$SyVendor = 'Інше'   # the brand list on Synthetic has neither the shop nor the factories; she picks "Інше"

# category code -> name on Synthetic
$SyCatName = @{
  'C762766' = 'Ліжка та каркаси'
  'C326696' = 'Комоди'
  'C526222' = 'Тумби та підставки для взуття'
  'C352215' = 'Дзеркала'
  'C162424' = 'Дзеркала для ванної кімнати'
  'C972614' = 'Косметичні дзеркала'
  'C635050' = 'Туалетні столики'
  'C653316' = 'Приліжкові тумби'
  'C487583' = 'Шафа'
  'C967313' = 'Полиці для будинку'
  'C754109' = 'Підлогові і підвісні передпокої'
  'C067557' = "Комп'ютерні та письмові столи"
  'C964447' = 'Тумби для ванної'
  'C342205' = 'Стільці і табурети'
  'C686196' = 'Барні стільці'
}

# kind of goods -> Synthetic category code, product type code (sy_type)
$Sy = @{
  bed        = @('C762766', 'PTD-00115')   # Ліжко
  komod      = @('C326696', 'PTD-01954')   # Комоди
  tv         = @('C326696', 'PTD-01954')   # no TV-stand category on Synthetic: "Комоди та тумби"
  shoe       = @('C526222', 'PTD-03653')   # Тумби під взуття
  mirror     = @('C352215', 'PTD-03664')   # Інтер'єрні дзеркала
  bathmirror = @('C162424', 'PTD-4262')    # Дзеркала у ванну (set up properly)
  cosmetic   = @('C972614', 'PTD-00390')   # Дзеркала косметичні (set up properly)
  dressing   = @('C635050', 'PTD-4496')    # Туалетні столики
  bedside    = @('C653316', 'PTD-01016')   # Приліжкові тумби
  wardrobe   = @('C487583', 'PTD-00116')   # Шафа
  shelf      = @('C967313', 'PTD-01758')   # Навісні полиці (set up properly; the only type in "Полиці, стелажі")
  hallway    = @('C754109', 'PTD-03652')   # Передпокій
  pc         = @('C067557', 'PTD-03650')   # Комп'ютерні столи
  desk       = @('C067557', 'PTD-03649')   # Письмові столи
  bath       = @('C964447', 'PTD-03666')   # Тумби у ванну
  stool      = @('C342205', 'PTD-01208')   # Табурети (poufs)
  chair      = @('C342205', 'PTD-03442')   # Стільці для кухні ("М'які крісла" has no types at all)
  barstool   = @('C686196', 'PTD-01759')   # Барні стільці
}

# VAYS supplier "Тип товара" -> kind
$SyVaysKind = @{
  'Кровать двуспальная' = 'bed'; 'Кровать односпальная' = 'bed'
  'Комод' = 'komod'; 'Тумба под телевизор' = 'tv'
  'Тумба для обуви' = 'shoe'; 'Полка для обуви' = 'shoe'
  'Зеркало' = 'mirror'; 'Трюмо (туалетный столик)' = 'dressing'; 'Тумба прикроватная' = 'bedside'
  'Антресоль' = 'wardrobe'; 'Пенал' = 'wardrobe'; 'Пенал для книг' = 'wardrobe'; 'Шкаф (комплект)' = 'wardrobe'
  'Шкаф распашной' = 'wardrobe'; 'Шкаф для книг' = 'wardrobe'; 'Комплект мебели в гостиную' = 'wardrobe'
  'Полка навесная' = 'shelf'; 'Полка' = 'shelf'; 'Стеллаж' = 'shelf'
  'Вешалка для прихожей' = 'hallway'; 'Вешалка' = 'hallway'; 'Комплект мебели в прихожую' = 'hallway'
  'Стол компьютерный' = 'pc'; 'Стол письменный' = 'desk'
  'Тумба под стиральную машину' = 'bath'
}
$SyVaysBathCat = '571'   # "Шафи для ванної кімнати": its pencil cases go to bathroom furniture

function Get-SyVays([string]$type, [string]$cat) {
  if ($cat -eq $SyVaysBathCat) { return $Sy.bath }
  if ($SyVaysKind.ContainsKey("$type")) { return $Sy[$SyVaysKind["$type"]] }
  return $null
}

function Get-SyOwn($it) {
  switch ($it.kind) {
    { $_ -in 'table', 'set', 'komod' } { return $Sy.dressing }
    'mirror' { if ($it.sub -eq 'bath') { return $Sy.bathmirror } elseif ($it.sub -eq 'cosmetic') { return $Sy.cosmetic } else { return $Sy.mirror } }
    'shelf' { return $Sy.shelf }
    'pouf' { return $Sy.stool }
    { $_ -in 'chair', 'armchair' } { return $Sy.chair }
    'barstool' { return $Sy.barstool }
  }
  return $null
}

# <yml_catalog xmlns:sy="...">
function Write-SyNamespace($w) { $w.WriteAttributeString('xmlns', 'sy', 'http://www.w3.org/2000/xmlns/', $SyNs) }

# categories = the Synthetic categories in use (id and sy_code are the Synthetic code); goods without a mapping
# keep their own category, without sy_code
function Write-SyCategories($w, [string[]]$codes, $fallback) {
  $w.WriteStartElement('categories')
  foreach ($c in @($codes | Sort-Object -Unique)) {
    $w.WriteStartElement('category'); $w.WriteAttributeString('id', $c); $w.WriteAttributeString('sy_code', $c); $w.WriteString($SyCatName[$c]); $w.WriteEndElement()
  }
  foreach ($k in $fallback.Keys) { $w.WriteStartElement('category'); $w.WriteAttributeString('id', $k); $w.WriteString($fallback[$k]); $w.WriteEndElement() }
  $w.WriteEndElement()
}

# ======================================================================
#  ATTRIBUTES (Synthetic 2026-11-30: "attribute values are missing in the files")
# ======================================================================
# Dictionaries exported from Правила синхронізації > Завантажити атрибути / Завантажити значення атрибутів (CSV),
# one pair per category Synthetic has opened (2026-12-09: 9 categories; 2026-12-18: + шафа, ліжка, тумби для взуття, стільці, барні). When it opens more categories, export
# their CSVs into synthetic-attrs\ too; nothing else needs to change.
# <param name="Колір" sy_attr_code="AND-..." sy_value_code="VLD-...">Білий</param>; numbers: sy_unit_code, no value code
$SyAttrDir = Join-Path $PSScriptRoot 'synthetic-attrs'
$SyAttr = @{}   # "PTD-x|назва атрибуту" -> attribute
$SyVal = @{}    # "PTD-x|AND-y|значення" -> value code
if (Test-Path -LiteralPath $SyAttrDir) {
  foreach ($f in Get-ChildItem -LiteralPath $SyAttrDir -Filter '*.csv') {
    foreach ($r in (Import-Csv -LiteralPath $f.FullName -Encoding UTF8)) {
      if ($r.PSObject.Properties['Код значення атрибуту']) {
        $SyVal["$($r.'Код типу товару')|$($r.'Код атрибуту')|$("$($r.'Значення атрибуту uk')".Trim().ToLower())"] = $r.'Код значення атрибуту'
      } else {
        $SyAttr["$($r.'Код типу товару')|$("$($r.'Назва атрибуту uk')".Trim().ToLower())"] = @{
          code = $r.'Код атрибуту'; numeric = ($r.'Тип даних атрибуту' -eq 'NUMERIC'); multi = ($r.'Чи дозволено декілька значень' -eq 'Так')
        }
      }
    }
  }
}
# our colour -> Synthetic values to try, best first (each attribute has its own short list)
$SyColorTry = @{
  'антрацит' = @('Антрацит', 'Графіт', 'Графітовий', 'Темно-сірий', 'Сірий')
  'білий' = @('Білий'); 'чорний' = @('Чорний')
  'венге' = @('Венге', 'Темно-коричневий', 'Коричневий'); 'венге темний' = @('Венге', 'Темно-коричневий', 'Коричневий')
  'дуб сонома' = @('Дуб Сонома', 'Світлий дуб', 'Дуб', 'Бежевий', 'Натуральний')
  'дуб аппалачі' = @('Світлий дуб', 'Дуб', 'Бежевий', 'Натуральний')
  'бетон' = @('Сірий', 'Світло-сірий'); 'сірий' = @('Сірий'); 'графіт' = @('Графіт', 'Графітовий', 'Темно-сірий', 'Сірий')
  'золото' = @('Золотистий', 'Золотий'); 'золотий' = @('Золотистий', 'Золотий'); 'срібло' = @('Сріблястий'); 'срібний' = @('Сріблястий')
  'бежевий' = @('Бежевий'); 'коричневий' = @('Коричневий'); 'рожевий' = @('Рожевий'); 'хром' = @('Хром', 'Сріблястий')
  # her own goods (factory décor names -> nearest colour in Synthetic's filter)
  'кашемір' = @('Світло-бежевий', 'Бежевий'); 'німфея альба' = @('Білий'); 'сіра мишка' = @('Сірий')
  'бетон style' = @('Сірий', 'Світло-сірий'); 'бетон темний' = @('Темно-сірий', 'Сірий')
  'дуб артизан' = @('Дуб', 'Світло-коричневий', 'Коричневий'); 'дуб ліворно' = @('Дуб', 'Світлий дуб', 'Бежевий')
  'горіх франклін' = @('Горіх', 'Коричневий'); 'самоа димчастий' = @('Сіро-коричневий', 'Сірий')
  'венге магія' = @('Венге магія', 'Венге', 'Коричневий'); 'урбан лайт' = @('Світло-сірий', 'Сірий')
}
function Find-SyAttr([string]$type, [string[]]$names) {
  foreach ($n in $names) { $a = $SyAttr["$type|$($n.ToLower())"]; if ($a) { return $a } }
  return $null
}
function Find-SyVal([string]$type, $attr, [string[]]$tries) {
  foreach ($t in $tries) { $v = $SyVal["$type|$($attr.code)|$("$t".Trim().ToLower())"]; if ($v) { return @($t, $v) } }
  return $null
}
# $d: color ("антрацит / білий фасад"), W / D / H in mm, drawers, doors, country, body, facade, top, material,
# style, shape (plain words as on our side), dims (free text)
function Get-SyParams([string]$type, [hashtable]$d) {
  $res = New-Object System.Collections.Generic.List[object]
  if (-not $type) { return , $res }
  $a = Find-SyAttr $type @('Колір', 'Колір корпусу', 'Колір рами', 'Колір товару')
  if ($a -and $d.color) {
    $seen = @{}
    foreach ($part in ("$($d.color)" -split '\s*/\s*')) {
      $p = ($part -replace '\s+(фасади?|планки|корпус|рама)$', '').Trim().ToLower()
      if (-not $p) { continue }
      $tries = $(if ($SyColorTry.ContainsKey($p)) { $SyColorTry[$p] } else { @($p) })
      $v = Find-SyVal $type $a $tries
      if ($v -and -not $seen[$v[1]]) { $seen[$v[1]] = $true; $res.Add(@{ name = 'Колір'; attr = $a.code; val = $v[1]; text = $v[0] }); if (-not $a.multi) { break } }
    }
  }
  $lists = @(
    @(@('Країна виробництва'), $d.country), @(@('Матеріал корпусу'), $d.body), @(@('Матеріал фасаду'), $d.facade),
    @(@('Матеріал стільниці'), $d.top), @(@('Матеріал', 'Матеріал рами'), $d.material), @(@('Стиль'), $d.style), @(@('Форма'), $d.shape),
    @(@('Кількість ящиків'), $d.drawers), @(@('Кількість дверцят', 'Кількість дверок'), $d.doors)
  )
  foreach ($x in $lists) {
    if (-not $x[1]) { continue }
    $a = Find-SyAttr $type $x[0]; if (-not $a) { continue }
    $v = Find-SyVal $type $a @("$($x[1])"); if ($v) { $res.Add(@{ name = $x[0][0]; attr = $a.code; val = $v[1]; text = $v[0] }) }
  }
  foreach ($x in @(@('Ширина', $d.W), @('Глибина', $d.D), @('Висота', $d.H), @('Діаметр', $d.diam))) {
    if (-not $x[1]) { continue }
    $a = Find-SyAttr $type @($x[0]); if (-not $a -or -not $a.numeric) { continue }
    $res.Add(@{ name = $x[0]; attr = $a.code; unit = 'AUD-00004'; text = "$($x[1])" })   # mm
  }
  if ($d.dims) { $a = Find-SyAttr $type @('Розміри'); if ($a) { $res.Add(@{ name = 'Розміри'; attr = $a.code; text = "$($d.dims)" }) } }
  return , $res
}
function Write-SyParams($w, $list) {
  foreach ($p in $list) {
    $w.WriteStartElement('param'); $w.WriteAttributeString('name', $p.name); $w.WriteAttributeString('sy_attr_code', $p.attr)
    if ($p.val) { $w.WriteAttributeString('sy_value_code', $p.val) }
    if ($p.unit) { $w.WriteAttributeString('sy_unit_code', $p.unit) }
    $w.WriteString($p.text); $w.WriteEndElement()
  }
}

# Synthetic-only offer tags
function Write-SyOffer($w, $map, [int]$warranty, [decimal]$oldPrice, [decimal]$price, $stock) {
  if ($map) { $w.WriteElementString('sy_type', $map[1]) }
  $w.WriteElementString('vendor', $SyVendor)
  $w.WriteElementString('state', 'new')
  if ($null -ne $stock) { $w.WriteElementString('stock_quantity', "$stock") }
  if ($warranty -gt 0) { $w.WriteElementString('sy_warranty', "$warranty") }
  if ($oldPrice -gt $price) { $w.WriteElementString('sy_price_old', $oldPrice.ToString('0.##', [Globalization.CultureInfo]::InvariantCulture)) }
}
