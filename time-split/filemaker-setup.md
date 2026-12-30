# Time split: FileMaker setup

Draft. The screen was tested in a browser with sample data. The FileMaker scripts have not been run.
Check every table and field name. The estimate fields are `Tier` and `Exp_Dep`; the time-record matching fields (`EMP`, `Department`) still need confirming.

## Add to Estimate

- Field `Estimate::Qty_Split` (number): the allocated actual hours per line. Kept apart from `Qty_A`, so billing the higher of estimate or actual never overwrites it.
- Text field `UI::TimeSplitHTML` (global): holds the contents of `time-split.html`. Fill it from a startup script, or store it in a one-record table.
- A layout with a web viewer named `split`, set to `UI::TimeSplitHTML`, with **Allow JavaScript to perform FileMaker scripts** turned on.
- A button that sets `$$splitWO` to the WO number and goes to that layout.
- A table occurrence for `Production Labor Current` in the Estimate file.

## Matching

Time matches an estimate line on Code, Type, Tier and Dep (`Exp_Dep` against `Department`). Wage Type `S` = `Labor`, `O` = `Labor OT`, `D` = `Labor DT` (confirm the `D`).
Bundled `~~` lines are left out. Only groups with more than one line appear.

## Script: Time Split: Load

```
Set Variable [ $wo ; $$splitWO ]
Set Variable [ $us ; Char ( 31 ) ]
Set Variable [ $rs ; Char ( 30 ) ]

Set Variable [ $lines ; ExecuteSQL (
  "SELECT \"Code\", \"Type Code\", \"Tier\", \"Exp_Dep\", \"PrimaryKey\", \"Block\", \"Item\", \"Qty\", \"Qty_Split\", \"id_InvFinal\"
   FROM \"Estimate\" WHERE \"WO_Number\" = ? AND \"Type Code\" IN ('Labor','Labor OT','Labor DT')
   AND (\"Block\" IS NULL OR \"Block\" <> '~~')
   ORDER BY \"Code\", \"Type Code\", \"Tier\", \"Exp_Dep\", \"Block\"" ; $us ; $rs ; $wo ) ]
Set Variable [ $time ; ExecuteSQL (
  "SELECT \"Sub Code\", \"Wage Type\", \"EMP\", \"Department\", \"Date\", \"Name\", \"Hrs\"
   FROM \"Production Labor Current\" WHERE \"id_WO\" = ?
   ORDER BY \"Sub Code\", \"Date\"" ; $us ; $rs ; $wo ) ]
If [ $lines = "?" or $time = "?" ]
  Show Custom Dialog [ "Query failed" ; "Check the table and field names." ]
  Exit Script [ ]
End If

# Each result becomes a list of rows; $key identifies a group
# 1. Total the time by key
Set Variable [ $t ; "{}" ]
Set Variable [ $rows ; Substitute ( $time ; [ "¶" ; " " ] ; [ $rs ; "¶" ] ) ]
Set Variable [ $i ; 0 ]
Loop
  Set Variable [ $i ; $i + 1 ]
  Exit Loop If [ $i > ValueCount ( $rows ) ]
  Set Variable [ $f ; Substitute ( GetValue ( $rows ; $i ) ; $us ; "¶" ) ]
  Set Variable [ $type ; Case ( GetValue ( $f ; 2 ) = "O" ; "Labor OT" ;
                                GetValue ( $f ; 2 ) = "D" ; "Labor DT" ; "Labor" ) ]
  Set Variable [ $key ; "k" & HexEncode ( TextEncode ( GetValue ( $f ; 1 ) & "|" & $type & "|" &
                        GetValue ( $f ; 3 ) & "|" & GetValue ( $f ; 4 ) ; "utf-8" ; 1 ) ) ]
  # HexEncode keeps the key safe to use as a JSON name
  Set Variable [ $n ; ValueCount ( JSONListKeys ( $t ; $key & ".entries" ) ) ]
  Set Variable [ $t ; JSONSetElement ( $t ;
    [ $key & ".code" ; GetValue ( $f ; 1 ) ; JSONString ] ;
    [ $key & ".type" ; $type ; JSONString ] ;
    [ $key & ".tier" ; GetValue ( $f ; 3 ) ; JSONString ] ;
    [ $key & ".dep" ; GetValue ( $f ; 4 ) ; JSONString ] ;
    [ $key & ".actual" ; GetAsNumber ( JSONGetElement ( $t ; $key & ".actual" ) ) + GetAsNumber ( GetValue ( $f ; 7 ) ) ; JSONNumber ] ;
    [ $key & ".entries[" & $n & "].date" ; GetValue ( $f ; 5 ) ; JSONString ] ;
    [ $key & ".entries[" & $n & "].name" ; GetValue ( $f ; 6 ) ; JSONString ] ;
    [ $key & ".entries[" & $n & "].hrs" ; GetAsNumber ( GetValue ( $f ; 7 ) ) ; JSONNumber ] ) ]
End Loop

# 2. Attach estimate lines to their group
Set Variable [ $rows ; Substitute ( $lines ; [ "¶" ; " " ] ; [ $rs ; "¶" ] ) ]
Set Variable [ $i ; 0 ]
Loop
  Set Variable [ $i ; $i + 1 ]
  Exit Loop If [ $i > ValueCount ( $rows ) ]
  Set Variable [ $f ; Substitute ( GetValue ( $rows ; $i ) ; $us ; "¶" ) ]
  Set Variable [ $key ; "k" & HexEncode ( TextEncode ( GetValue ( $f ; 1 ) & "|" & GetValue ( $f ; 2 ) & "|" &
                        GetValue ( $f ; 3 ) & "|" & GetValue ( $f ; 4 ) ; "utf-8" ; 1 ) ) ]
  Set Variable [ $n ; ValueCount ( JSONListKeys ( $t ; $key & ".lines" ) ) ]
  Set Variable [ $p ; $key & ".lines[" & $n & "]." ]
  Set Variable [ $t ; JSONSetElement ( $t ;
    [ $p & "id" ; GetValue ( $f ; 5 ) ; JSONString ] ;
    [ $p & "block" ; GetValue ( $f ; 6 ) ; JSONString ] ;
    [ $p & "item" ; GetValue ( $f ; 7 ) ; JSONString ] ;
    [ $p & "est" ; GetAsNumber ( GetValue ( $f ; 8 ) ) ; JSONNumber ] ;
    [ $p & "split" ; GetValue ( $f ; 9 ) ; JSONString ] ;
    [ $p & "locked" ; not IsEmpty ( GetValue ( $f ; 10 ) ) ; JSONBoolean ] ) ]
End Loop

# 3. Sort into groups to split and unmatched time
Set Variable [ $data ; JSONSetElement ( "{}" ;
  [ "wo" ; $wo ; JSONString ] ; [ "groups" ; "[]" ; JSONArray ] ; [ "unmatched" ; "[]" ; JSONArray ] ) ]
Set Variable [ $keys ; JSONListKeys ( $t ; "" ) ]
Set Variable [ $i ; 0 ]
Set Variable [ $g ; 0 ]
Set Variable [ $u ; 0 ]
Loop
  Set Variable [ $i ; $i + 1 ]
  Exit Loop If [ $i > ValueCount ( $keys ) ]
  Set Variable [ $item ; JSONGetElement ( $t ; GetValue ( $keys ; $i ) ) ]
  Set Variable [ $count ; ValueCount ( JSONListKeys ( $item ; "lines" ) ) ]
  Set Variable [ $hrs ; GetAsNumber ( JSONGetElement ( $item ; "actual" ) ) ]
  If [ $count > 1 and $hrs > 0 ]
    Set Variable [ $data ; JSONSetElement ( $data ; "groups[" & $g & "]" ; $item ; JSONObject ) ]
    Set Variable [ $g ; $g + 1 ]
  Else If [ $count = 0 and $hrs > 0 ]
    Set Variable [ $data ; JSONSetElement ( $data ;
      [ "unmatched[" & $u & "].code" ; JSONGetElement ( $item ; "code" ) ; JSONString ] ;
      [ "unmatched[" & $u & "].type" ; JSONGetElement ( $item ; "type" ) ; JSONString ] ;
      [ "unmatched[" & $u & "].tier" ; JSONGetElement ( $item ; "tier" ) ; JSONString ] ;
      [ "unmatched[" & $u & "].dep" ; JSONGetElement ( $item ; "dep" ) ; JSONString ] ;
      [ "unmatched[" & $u & "].hrs" ; $hrs ; JSONNumber ] ) ]
    Set Variable [ $u ; $u + 1 ]
  End If
End Loop

Perform JavaScript in Web Viewer [ Object Name: "split" ; Function Name: "loadData" ; Parameters: $data ]
```

## Script: Time Split: Save

```
Set Error Capture [ On ]
Set Variable [ $p ; Get ( ScriptParameter ) ]
Set Variable [ $n ; ValueCount ( JSONListKeys ( $p ; "lines" ) ) ]
Set Variable [ $code ; JSONGetElement ( $p ; "code" ) ]
Set Variable [ $type ; JSONGetElement ( $p ; "type" ) ]
Set Variable [ $tier ; JSONGetElement ( $p ; "tier" ) ]
Set Variable [ $dep ; JSONGetElement ( $p ; "dep" ) ]
Set Variable [ $wage ; Case ( $type = "Labor OT" ; "O" ; $type = "Labor DT" ; "D" ; "S" ) ]

# Re-read the logged total, in case time was added while the screen was open
Set Variable [ $actual ; ExecuteSQL (
  "SELECT SUM(\"Hrs\") FROM \"Production Labor Current\"
   WHERE \"id_WO\" = ? AND \"Sub Code\" = ? AND \"EMP\" = ? AND \"Department\" = ? AND UPPER(\"Wage Type\") = ?" ;
  "" ; "" ; JSONGetElement ( $p ; "wo" ) ; $code ; $tier ; $dep ; $wage ) ]
Set Variable [ $sum ; 0 ]
Set Variable [ $i ; 0 ]
Loop
  Exit Loop If [ $i ≥ $n ]
  Set Variable [ $sum ; $sum + JSONGetElement ( $p ; "lines[" & $i & "].split" ) ]
  Set Variable [ $i ; $i + 1 ]
End Loop
Set Variable [ $message ; "OK" ]
If [ Round ( $sum - GetAsNumber ( $actual ) ; 2 ) ≠ 0 ]
  Set Variable [ $message ; "Logged hours changed. Reopen the screen." ]
Else
  Open Transaction
    New Window [ Layout: "API_Estimate" ; Top: -5000 ; Left: -5000 ]   # keeps the screen loaded
    Set Variable [ $i ; 0 ]
    Loop
      Exit Loop If [ $i ≥ $n ]
      Enter Find Mode [ Pause: Off ]
      Set Field [ Estimate::PrimaryKey ; "==" & JSONGetElement ( $p ; "lines[" & $i & "].id" ) ]
      Perform Find [ ]
      If [ Get ( FoundCount ) ≠ 1 ]
        Set Variable [ $message ; "Estimate line not found. Nothing saved." ]
        Revert Transaction [ ]
      End If
      Set Field [ Estimate::Qty_Split ; JSONGetElement ( $p ; "lines[" & $i & "].split" ) ]
      If [ Get ( LastError ) ≠ 0 ]
        Set Variable [ $message ; "A line is in use. Nothing saved." ]
        Revert Transaction [ ]
      End If
      Set Variable [ $i ; $i + 1 ]
    End Loop
  Commit Transaction
  Close Window [ Current Window ]
End If
Perform JavaScript in Web Viewer [ Object Name: "split" ; Function Name: "saveResult" ;
  Parameters: $code , $type , $tier , $dep , $message ]
```

## Check before using

- The group totals match a manual sum for one work order.
- A split that does not add up cannot be saved.
- Invoiced lines show as locked.

## Then

Tell the invoicing step to use `Qty_Split` as the allocated actual for these lines, and to bill the higher of `Qty` and `Qty_Split`.
