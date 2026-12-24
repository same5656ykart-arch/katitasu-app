// ============================================================
// アプリ用 単価ファイル（客出し単価＋暗号化した原価）
// ※ tools/build_prices.py（Excelから）または アプリの原価マスター画面から生成します。
//    手で直さないでください。原価は合言葉がないと読めません。
//    生成日: 2026-12-24
// ============================================================
window.PRICE_TABLE = {
 "version": 10,
 "generatedAt": "2026-12-24",
 "settings": {
  "company": "株式会社ワイケイアート",
  "companyInfo": "",
  "overheadRate": 0.0,
  "taxRate": 10.0,
  "defaultNote": "※本書は現地調査時の概算見積です。詳細調査・商品選定後に正式見積をご提出します。\n※解体後に下地の腐食等が見つかった場合、別途費用が発生することがあります。"
 },
 "marginTarget": 15.0,
 "items": {
  "floor_over": {
   "name": "フローリング増し張り",
   "unit": "㎡",
   "qtyFrom": "floor",
   "price": 0
  },
  "door_replace": {
   "name": "建具交換",
   "unit": "枚",
   "price": 0
  },
  "cloth": {
   "name": "クロス張替え",
   "unit": "㎡",
   "qtyFrom": "cloth",
   "price": 1200
  },
  "cf": {
   "name": "クッションフロア張替え",
   "unit": "㎡",
   "qtyFrom": "floor",
   "price": 1200
  },
  "habaki": {
   "name": "巾木交換",
   "unit": "一式",
   "price": 0
  },
  "mawaribuchi": {
   "name": "廻り縁撤去",
   "unit": "一式",
   "price": 0
  },
  "window_paint": {
   "name": "窓枠塗装",
   "unit": "箇所",
   "price": 0
  },
  "window_dinoc": {
   "name": "窓枠ダイノック",
   "unit": "箇所",
   "price": 0
  },
  "light": {
   "name": "照明交換",
   "unit": "箇所",
   "price": 0
  },
  "knob": {
   "name": "ドアノブ交換",
   "unit": "箇所",
   "price": 0
  },
  "level": {
   "name": "レベル工事",
   "unit": "一式",
   "price": 0
  },
  "ac_outlet": {
   "name": "エアコンコンセント",
   "unit": "箇所",
   "price": 0
  },
  "okabe": {
   "name": "大壁化（天井4mmベニア増し張り＋壁組ボード張り）",
   "unit": "一式",
   "note": "既存が真壁の場合、洋室にするには大壁化が必要",
   "price": 101500
  },
  "veneer_cw": {
   "name": "天井＋壁 4mmベニア増し張り（砂壁の場合）",
   "unit": "一式",
   "note": "既存が砂壁なら、真壁のまま／和室のままクロスを張る場合に必要。大壁化する場合は不要",
   "price": 58900
  },
  "veneer_c": {
   "name": "天井 4mmベニア増し張り（板張り・ラミ天の場合）",
   "unit": "一式",
   "note": "天井が板張り（ラミ天）のとき。大壁化・天井＋壁増し張りをする場合は不要 ※原価は仮",
   "price": 0
  },
  "yuka_gumi": {
   "name": "畳→床材変更の下地工事（床組）",
   "unit": "一式",
   "note": "畳を撤去してフローリング等にする場合の下地",
   "price": 45300
  },
  "tatami_omote": {
   "name": "畳 表替え",
   "unit": "枚",
   "qtyFrom": "tatami",
   "price": 0
  },
  "fusuma": {
   "name": "襖 張替え",
   "unit": "枚",
   "qtyDefault": 2,
   "price": 0
  },
  "shoji": {
   "name": "障子 張替え",
   "unit": "枚",
   "qtyDefault": 2,
   "price": 0
  },
  "aku": {
   "name": "木部あく抜き・オイルステイン",
   "unit": "一式",
   "price": 0
  },
  "oshiire_cf": {
   "name": "押入れCF",
   "unit": "一式",
   "price": 0
  },
  "oshiire_over": {
   "name": "押入れ増し張り",
   "unit": "一式",
   "price": 0
  },
  "genkan_door": {
   "name": "玄関ドア交換（ワイケイ材工）",
   "unit": "一式",
   "price": 0
  },
  "key": {
   "name": "鍵交換",
   "unit": "箇所",
   "price": 0
  },
  "kamachi": {
   "name": "框（上がり框）",
   "unit": "一式",
   "price": 0
  },
  "getabako": {
   "name": "下駄箱交換",
   "unit": "一式",
   "price": 0
  },
  "kitchen": {
   "name": "システムキッチン交換",
   "unit": "一式",
   "grades": [
    {
     "name": "標準",
     "price": 0
    },
    {
     "name": "上位",
     "price": 0
    }
   ]
  },
  "kitchen_faucet": {
   "name": "キッチン水栓交換",
   "unit": "箇所",
   "price": 0
  },
  "bath_zairai_ub": {
   "name": "在来浴室 → ユニットバス化（解体含む）",
   "unit": "一式",
   "grades": [
    {
     "name": "標準",
     "price": 0
    },
    {
     "name": "上位",
     "price": 0
    }
   ]
  },
  "bath_ub": {
   "name": "ユニットバス交換",
   "unit": "一式",
   "grades": [
    {
     "name": "標準",
     "price": 0
    },
    {
     "name": "上位",
     "price": 0
    }
   ]
  },
  "bath_door": {
   "name": "浴室ドア交換",
   "unit": "箇所",
   "price": 0
  },
  "bath_fan": {
   "name": "浴室換気扇交換",
   "unit": "箇所",
   "price": 0
  },
  "toilet": {
   "name": "トイレ交換（便器＋温水洗浄便座）",
   "unit": "一式",
   "grades": [
    {
     "name": "標準",
     "price": 0
    },
    {
     "name": "上位",
     "price": 0
    }
   ]
  },
  "toilet_interior": {
   "name": "トイレ内装（クロス・CF）",
   "unit": "一式",
   "price": 0
  },
  "washstand": {
   "name": "洗面化粧台交換",
   "unit": "一式",
   "grades": [
    {
     "name": "標準",
     "price": 0
    },
    {
     "name": "上位",
     "price": 0
    }
   ]
  },
  "wash_interior": {
   "name": "洗面所内装（クロス・CF）",
   "unit": "一式",
   "price": 0
  },
  "ext_wall": {
   "name": "外壁のみ塗装（足場込）",
   "unit": "一式",
   "price": 470600
  },
  "ext_wall_roof": {
   "name": "外壁・屋根塗装（足場込）",
   "unit": "一式",
   "price": 600000
  },
  "ext_wash": {
   "name": "高圧洗浄のみ（足場込）",
   "unit": "一式",
   "price": 0
  },
  "carport_rm": {
   "name": "カーポート撤去",
   "unit": "台",
   "price": 0
  },
  "gate_rm": {
   "name": "門扉撤去",
   "unit": "一式",
   "price": 0
  },
  "weed_sheet": {
   "name": "防草シート＋砕石",
   "unit": "㎡",
   "qtyDefault": 10,
   "price": 0
  },
  "cut_tree": {
   "name": "伐採",
   "unit": "本",
   "price": 0
  },
  "root_rm": {
   "name": "抜根",
   "unit": "本",
   "price": 0
  },
  "stone_rm": {
   "name": "天然石撤去",
   "unit": "一式",
   "price": 0
  },
  "shed_rm": {
   "name": "物置撤去",
   "unit": "台",
   "price": 0
  },
  "nureen_rm": {
   "name": "濡れ縁撤去",
   "unit": "一式",
   "price": 0
  },
  "od_ceiling": {
   "name": "照明器具（シーリングライト）",
   "unit": "台",
   "price": 0
  },
  "od_downlight": {
   "name": "照明器具（ダウンライト）",
   "unit": "台",
   "price": 0
  },
  "od_porch": {
   "name": "玄関灯・外灯",
   "unit": "台",
   "price": 0
  },
  "od_switch": {
   "name": "スイッチ・コンセント交換",
   "unit": "箇所",
   "price": 0
  },
  "od_panel": {
   "name": "分電盤",
   "unit": "台",
   "price": 0
  },
  "od_fan": {
   "name": "換気扇",
   "unit": "台",
   "price": 0
  },
  "od_intercom": {
   "name": "インターホン（モニター付）",
   "unit": "台",
   "price": 0
  },
  "od_antenna": {
   "name": "TVアンテナ",
   "unit": "一式",
   "price": 0
  },
  "od_aircon": {
   "name": "エアコン本体",
   "unit": "台",
   "price": 0
  },
  "od_lumber": {
   "name": "構造材・下地材",
   "unit": "一式",
   "price": 0
  },
  "od_flooring": {
   "name": "フローリング材",
   "unit": "㎡",
   "price": 0
  },
  "od_habaki": {
   "name": "巾木材",
   "unit": "m",
   "price": 0
  },
  "od_mawari": {
   "name": "廻り縁材",
   "unit": "m",
   "price": 0
  },
  "od_door": {
   "name": "建具（室内ドア）",
   "unit": "枚",
   "price": 0
  },
  "od_plywood": {
   "name": "合板・ベニヤ",
   "unit": "枚",
   "price": 0
  },
  "od_zosaku": {
   "name": "造作材",
   "unit": "一式",
   "price": 0
  },
  "od_cloth": {
   "name": "クロス材",
   "unit": "㎡",
   "price": 0
  },
  "od_cf": {
   "name": "クッションフロア材",
   "unit": "㎡",
   "price": 0
  },
  "od_board": {
   "name": "石膏ボード",
   "unit": "枚",
   "price": 500
  },
  "od_insul": {
   "name": "断熱材",
   "unit": "㎡",
   "price": 0
  },
  "od_tatami": {
   "name": "畳（新調）",
   "unit": "枚",
   "price": 0
  },
  "od_sash": {
   "name": "サッシ・窓",
   "unit": "箇所",
   "price": 0
  },
  "od_siding": {
   "name": "外壁材・サイディング",
   "unit": "㎡",
   "price": 0
  },
  "od_paint": {
   "name": "塗料",
   "unit": "缶",
   "price": 0
  },
  "od_key_cyl": {
   "name": "玄関錠交換（シリンダー）",
   "unit": "箇所",
   "price": 0
  },
  "od_key_dim": {
   "name": "玄関錠交換（ディンプル）",
   "unit": "箇所",
   "price": 0
  },
  "od_key_back": {
   "name": "勝手口錠交換",
   "unit": "箇所",
   "price": 0
  },
  "od_key_room": {
   "name": "室内錠交換",
   "unit": "箇所",
   "price": 0
  },
  "od_key_copy": {
   "name": "合鍵作成",
   "unit": "本",
   "price": 0
  },
  "od_jk_pump": {
   "name": "浄化槽 汲み取り",
   "unit": "一式",
   "price": 53000
  },
  "od_jk_clean": {
   "name": "浄化槽 清掃・点検",
   "unit": "一式",
   "price": 0
  },
  "od_jk_remove": {
   "name": "浄化槽 撤去・埋め戻し",
   "unit": "一式",
   "price": 0
  },
  "od_sewer": {
   "name": "下水接続工事",
   "unit": "一式",
   "price": 0
  },
  "od_carp": {
   "name": "大工手間",
   "unit": "人工",
   "price": 29500
  },
  "od_interior": {
   "name": "内装手間",
   "unit": "人工",
   "price": 0
  },
  "od_misc": {
   "name": "雑工・養生",
   "unit": "人工",
   "price": 0
  },
  "od_demo": {
   "name": "解体手間",
   "unit": "人工",
   "price": 0
  },
  "od_haul": {
   "name": "運搬・搬出",
   "unit": "回",
   "price": 0
  },
  "od_manage": {
   "name": "現場管理費",
   "unit": "一式",
   "price": 0
  },
  "sb_toilet": {
   "name": "トイレ交換工事",
   "unit": "台",
   "price": 21200
  },
  "sb_wash": {
   "name": "化粧台交換工事",
   "unit": "台",
   "price": 23600
  },
  "sb_laundry_drain": {
   "name": "洗濯排水（材工）",
   "unit": "個",
   "price": 4800
  },
  "sb_laundry_faucet": {
   "name": "洗濯水栓（材工）",
   "unit": "個",
   "price": 8900
  },
  "sb_kitchen_asm": {
   "name": "キッチン組み立て",
   "unit": "台",
   "price": 47100
  },
  "sb_bath_pipe": {
   "name": "浴室交換に伴う配管工事",
   "unit": "一式",
   "price": 47100
  },
  "sb_kitchen_pipe": {
   "name": "キッチン交換に伴う配管工事",
   "unit": "一式",
   "price": 29500
  },
  "sb_heater": {
   "name": "給湯器交換工事",
   "unit": "台",
   "price": 23600
  },
  "sb_bath_doma": {
   "name": "浴室土間打ち",
   "unit": "一式",
   "price": 41200
  },
  "sb_opt_kitchen_move": {
   "name": "【オプション】キッチン位置変えの配管工事（追加）",
   "unit": "一式",
   "price": 29500
  },
  "sb_opt_bath_hatsuri": {
   "name": "【オプション】浴室拡張に伴う基礎ハツリなど（追加）",
   "unit": "一式",
   "price": 17700
  },
  "dk_outlet_full": {
   "name": "コンセント・スイッチ交換（フル）",
   "unit": "一式",
   "price": 94200
  },
  "dk_sleeve": {
   "name": "スリーブキャップ交換",
   "unit": "一式",
   "price": 11800
  },
  "dk_circuit_bathfan": {
   "name": "専用回路（浴室換気扇用）※分電盤まで近い場合",
   "unit": "一式",
   "price": 11800
  },
  "dk_circuit_ac": {
   "name": "専用回路（エアコンコンセントが無い部屋）",
   "unit": "箇所",
   "price": 11800
  },
  "dk_tv": {
   "name": "TVコンセント新設・位置替え",
   "unit": "箇所",
   "price": 11800
  },
  "dk_kitchen_duct": {
   "name": "キッチン交換に伴うダクト接続・延長",
   "unit": "一式",
   "price": 7100
  },
  "dk_kitchen_wiring": {
   "name": "キッチン交換に伴う手元灯・レンジフード・コンセントの切り回し",
   "unit": "一式",
   "price": 17700
  },
  "dk_bath_duct": {
   "name": "浴室交換に伴うダクト接続・延長",
   "unit": "一式",
   "price": 7100
  },
  "dk_opt_bath_hole": {
   "name": "【オプション】浴室ダクトの穴あけ（追加）",
   "unit": "一式",
   "price": 5900
  },
  "dk_bath_wiring": {
   "name": "浴室交換に伴う照明・リモコン・電源の配線工事",
   "unit": "一式",
   "price": 29500
  },
  "dk_intercom": {
   "name": "インターホン交換（移設費含む）",
   "unit": "一式",
   "price": 9500
  },
  "dk_heater_remote": {
   "name": "給湯器リモコン取り付け（キッチン・浴室。移設費・浴室コーキング含む）",
   "unit": "一式",
   "price": 8300
  },
  "dk_panel": {
   "name": "分電盤交換（材工・移設費含む）",
   "unit": "一式",
   "price": 41200
  },
  "dk_light": {
   "name": "照明取り付け及び配線",
   "unit": "一式",
   "price": 23600
  },
  "sb_full": {
   "name": "【フル】設備工事 一式",
   "unit": "一式",
   "note": "トイレ交換・化粧台交換・洗濯排水・洗濯水栓・キッチン組み立て・浴室/キッチン交換の配管・給湯器交換・浴室土間打ち。オプション（キッチン位置変え・浴室拡張のハツリ）は別",
   "price": 246500
  },
  "dk_full": {
   "name": "【フル】電気工事 一式",
   "unit": "一式",
   "note": "コンセント・スイッチ交換、分電盤交換、照明交換、水回りの配線・ダクト工事、スリーブ交換、エアコン・TV各部屋配線",
   "price": 270600
  },
  "kc_same": {
   "name": "キッチン交換（位置そのまま）",
   "unit": "一式",
   "price": 76500
  },
  "kc_move": {
   "name": "キッチン交換（位置が変わる）",
   "unit": "一式",
   "price": 105900
  },
  "wc_swap": {
   "name": "トイレ交換",
   "unit": "台",
   "price": 21200
  },
  "ub_from_zairai": {
   "name": "浴室交換（既存が在来）",
   "unit": "一式",
   "price": 88300
  },
  "ub_from_ub": {
   "name": "浴室交換（既存がユニットバス）",
   "unit": "一式",
   "price": 47100
  },
  "ub_expand": {
   "name": "浴室拡張（基礎ハツリなど）",
   "unit": "一式",
   "price": 17700
  },
  "ws_same": {
   "name": "化粧台交換（その場で交換）",
   "unit": "台",
   "price": 23600
  },
  "ws_move": {
   "name": "化粧台交換（位置替えあり）",
   "unit": "台",
   "price": 0
  },
  "laundry_new": {
   "name": "洗濯機置き場新設",
   "unit": "一式",
   "price": 16500
  },
  "floor_tile": {
   "name": "フロアタイル張り",
   "unit": "㎡",
   "qtyFrom": "floor",
   "price": 0
  },
  "floor_choshaku": {
   "name": "長尺シート張り",
   "unit": "㎡",
   "qtyFrom": "floor",
   "price": 0
  },
  "habaki_paint": {
   "name": "巾木塗装",
   "unit": "一式",
   "price": 0
  },
  "mawari_swap": {
   "name": "廻り縁交換",
   "unit": "一式",
   "price": 0
  },
  "mawari_paint": {
   "name": "廻り縁塗装",
   "unit": "一式",
   "price": 0
  },
  "window_clean": {
   "name": "窓枠クリーニング",
   "unit": "箇所",
   "price": 0
  },
  "fukinuke": {
   "name": "吹き抜けあり（増額）",
   "unit": "一式",
   "price": 0
  },
  "window_swap": {
   "name": "窓交換",
   "unit": "箇所",
   "price": 0
  },
  "window_close": {
   "name": "窓潰し",
   "unit": "箇所",
   "price": 0
  },
  "wa_yo_shin": {
   "name": "和室→洋室化（真壁のまま・ベニヤ仕上げ） ※要確認",
   "unit": "一式",
   "price": 104100,
   "note": "6帖基準。和室の帖数を入れると材料分だけ帖数に比例します（人工は同じ）。※要確認：4mmベニヤ代が未計上（単価未定のため0円で計算）。ベニヤ単価が決まり次第更新",
   "scale": {
    "by": "tatami",
    "base": 6
   },
   "priceFixed": 88300
  },
  "wa_yo_o": {
   "name": "和室→洋室化（大壁にする・ボード仕上げ） ※要確認",
   "unit": "一式",
   "price": 146700,
   "note": "6帖基準。和室の帖数を入れると材料分だけ帖数に比例します（人工は同じ）。※要確認：4mmベニヤ代が未計上（単価未定のため0円で計算）。ベニヤ単価が決まり次第更新",
   "scale": {
    "by": "tatami",
    "base": 6
   },
   "priceFixed": 117700
  },
  "st_tesuri": {
   "name": "階段 手すり",
   "unit": "一式",
   "price": 0
  },
  "st_paint": {
   "name": "階段 塗装",
   "unit": "一式",
   "price": 0
  },
  "st_cf": {
   "name": "階段 CF",
   "unit": "一式",
   "price": 0
  },
  "st_nonslip": {
   "name": "階段 ノンスリップ",
   "unit": "一式",
   "price": 0
  },
  "sb_onetouch": {
   "name": "ワンタッチ水栓交換",
   "unit": "箇所",
   "price": 3600
  },
  "dk_fan_new": {
   "name": "換気扇新設",
   "unit": "箇所",
   "price": 9500
  },
  "gas_lp": {
   "name": "LPガス（ガスむすび：キッチン・UB）",
   "unit": "一式",
   "price": 47100
  },
  "cl_house": {
   "name": "クリーニング（1棟）",
   "unit": "棟",
   "price": 105900
  },
  "pt_inner": {
   "name": "内部塗装（1棟）",
   "unit": "棟",
   "price": 58900
  },
  "od_jk_blower": {
   "name": "浄化槽ブロワ交換",
   "unit": "棟",
   "price": 21200
  }
 },
 "common": [
  {
   "name": "クロス",
   "items": [
    "cloth"
   ],
   "labels": {
    "cloth": "クロス張替え"
   }
  },
  {
   "name": "床（メイン床材）",
   "note": "リビング・洋室・キッチンの床です。量は間取りから出します。トイレ・洗面室・階段は、部屋ごとに選びます（CFなど）",
   "exclusive": true,
   "items": [
    "floor_over",
    "cf",
    "floor_tile"
   ],
   "labels": {
    "floor_over": "フローリング",
    "cf": "CF",
    "floor_tile": "フロアタイル"
   }
  },
  {
   "name": "建具",
   "items": [
    "door_replace",
    "knob"
   ],
   "labels": {
    "door_replace": "全部交換",
    "knob": "ドアノブ交換"
   },
   "note": "枚数は間取りから出します（居室＋リビング＋トイレ＋洗面室）"
  },
  {
   "name": "巾木",
   "exclusive": true,
   "items": [
    "habaki",
    "habaki_paint"
   ],
   "labels": {
    "habaki": "交換",
    "habaki_paint": "塗装"
   }
  },
  {
   "name": "廻り縁",
   "exclusive": true,
   "items": [
    "mawari_swap",
    "mawari_paint",
    "mawaribuchi"
   ],
   "labels": {
    "mawari_swap": "交換",
    "mawari_paint": "塗装",
    "mawaribuchi": "撤去"
   }
  },
  {
   "name": "窓枠",
   "exclusive": true,
   "items": [
    "window_paint",
    "window_clean",
    "window_dinoc"
   ],
   "labels": {
    "window_paint": "塗装",
    "window_clean": "クリーニング",
    "window_dinoc": "ダイノックシート"
   }
  },
  {
   "name": "レベル工事",
   "items": [
    "level"
   ],
   "labels": {
    "level": "あり"
   }
  }
 ],
 "whole": [
  {
   "id": "setsubi",
   "name": "設備工事",
   "icon": "🔧",
   "note": "【フル】を押すと、個別の項目は自動で外れます（オプションは一緒に選べます）。工事費だけで、商品代は含みません",
   "full": "sb_full",
   "fullKeeps": [
    "sb_opt_kitchen_move",
    "sb_opt_bath_hatsuri",
    "sb_onetouch"
   ],
   "items": [
    "sb_full",
    "sb_toilet",
    "sb_wash",
    "sb_laundry_drain",
    "sb_laundry_faucet",
    "sb_kitchen_asm",
    "sb_bath_pipe",
    "sb_kitchen_pipe",
    "sb_heater",
    "sb_bath_doma",
    "sb_opt_kitchen_move",
    "sb_opt_bath_hatsuri",
    "sb_onetouch"
   ]
  },
  {
   "id": "denki",
   "name": "電気工事",
   "icon": "⚡",
   "note": "【フル】を押すと、個別の項目は自動で外れます（オプションは一緒に選べます）",
   "full": "dk_full",
   "fullKeeps": [
    "dk_opt_bath_hole",
    "dk_fan_new"
   ],
   "items": [
    "dk_full",
    "dk_outlet_full",
    "dk_sleeve",
    "dk_circuit_bathfan",
    "dk_circuit_ac",
    "dk_tv",
    "dk_kitchen_duct",
    "dk_kitchen_wiring",
    "dk_bath_duct",
    "dk_opt_bath_hole",
    "dk_bath_wiring",
    "dk_intercom",
    "dk_heater_remote",
    "dk_panel",
    "dk_light",
    "dk_fan_new"
   ]
  },
  {
   "id": "gas",
   "name": "ガス工事",
   "icon": "🔥",
   "note": "最初に都市ガスかLPガスかを確認。LPガスのときだけ選びます（キッチン・UBのガスむすび）。都市ガスなら選びません",
   "items": [
    "gas_lp"
   ]
  },
  {
   "id": "sonota",
   "name": "クリーニング・塗装・その他",
   "icon": "🧹",
   "items": [
    "cl_house",
    "pt_inner",
    "od_jk_pump",
    "od_jk_blower"
   ]
  }
 ],
 "rooms": [
  {
   "id": "genkan",
   "name": "玄関",
   "icon": "🚪",
   "defaultTatami": 2,
   "parts": [
    {
     "items": [
      "genkan_door",
      "key",
      "getabako"
     ],
     "labels": {
      "genkan_door": "玄関ドア交換",
      "key": "鍵交換",
      "getabako": "下駄箱交換"
     }
    },
    {
     "name": "床張り",
     "exclusive": true,
     "items": [
      "floor_tile",
      "floor_choshaku"
     ],
     "labels": {
      "floor_tile": "フロアタイル",
      "floor_choshaku": "長尺"
     }
    },
    {
     "name": "吹き抜け",
     "items": [
      "fukinuke"
     ],
     "labels": {
      "fukinuke": "あり"
     }
    }
   ]
  },
  {
   "id": "kitchen",
   "name": "キッチン",
   "icon": "🍳",
   "defaultTatami": 4.5,
   "parts": [
    {
     "name": "キッチン交換",
     "exclusive": true,
     "items": [
      "kc_same",
      "kc_move"
     ],
     "labels": {
      "kc_same": "位置そのまま",
      "kc_move": "位置が変わる"
     }
    },
    {
     "items": [
      "door_replace"
     ],
     "labels": {
      "door_replace": "建具交換"
     }
    },
    {
     "name": "床張り",
     "exclusive": true,
     "items": [
      "floor_over",
      "cf",
      "floor_tile"
     ],
     "labels": {
      "floor_over": "フローリング",
      "cf": "CF",
      "floor_tile": "フロアタイル"
     }
    }
   ],
   "main": true
  },
  {
   "id": "living",
   "name": "リビング",
   "icon": "🛋",
   "living": true,
   "parts": [
    {
     "items": [
      "door_replace"
     ],
     "labels": {
      "door_replace": "建具交換"
     }
    },
    {
     "name": "床張り",
     "exclusive": true,
     "items": [
      "floor_over",
      "cf",
      "floor_tile"
     ],
     "labels": {
      "floor_over": "フローリング",
      "cf": "CF",
      "floor_tile": "フロアタイル"
     }
    }
   ],
   "main": true
  },
  {
   "id": "toilet",
   "name": "トイレ",
   "icon": "🚽",
   "defaultTatami": 1,
   "parts": [
    {
     "items": [
      "wc_swap"
     ],
     "labels": {
      "wc_swap": "トイレ交換"
     }
    },
    {
     "items": [
      "door_replace"
     ],
     "labels": {
      "door_replace": "建具交換"
     }
    },
    {
     "name": "床張り",
     "exclusive": true,
     "items": [
      "floor_over",
      "cf",
      "floor_tile"
     ],
     "labels": {
      "floor_over": "フローリング",
      "cf": "CF",
      "floor_tile": "フロアタイル"
     }
    }
   ]
  },
  {
   "id": "bath",
   "name": "浴室",
   "icon": "🛁",
   "defaultTatami": 2,
   "parts": [
    {
     "name": "浴室交換",
     "exclusive": true,
     "items": [
      "ub_from_zairai",
      "ub_from_ub"
     ],
     "labels": {
      "ub_from_zairai": "既存が在来",
      "ub_from_ub": "既存がユニットバス"
     }
    },
    {
     "items": [
      "ub_expand",
      "window_swap",
      "window_close",
      "door_replace"
     ],
     "labels": {
      "ub_expand": "浴室拡張",
      "door_replace": "建具交換"
     }
    }
   ]
  },
  {
   "id": "wash",
   "name": "洗面室",
   "icon": "🚰",
   "defaultTatami": 2,
   "parts": [
    {
     "name": "化粧台交換",
     "exclusive": true,
     "items": [
      "ws_same",
      "ws_move"
     ],
     "labels": {
      "ws_same": "その場で交換",
      "ws_move": "位置替えあり"
     }
    },
    {
     "items": [
      "laundry_new",
      "window_swap",
      "window_close",
      "door_replace"
     ],
     "labels": {
      "door_replace": "建具交換"
     }
    },
    {
     "name": "床張り",
     "exclusive": true,
     "items": [
      "floor_over",
      "cf",
      "floor_tile"
     ],
     "labels": {
      "floor_over": "フローリング",
      "cf": "CF",
      "floor_tile": "フロアタイル"
     }
    }
   ]
  },
  {
   "id": "yo",
   "name": "洋室",
   "icon": "🛏",
   "count": 3,
   "defaultTatami": 6,
   "parts": [
    {
     "items": [
      "door_replace"
     ],
     "labels": {
      "door_replace": "建具交換"
     }
    },
    {
     "name": "床張り",
     "exclusive": true,
     "items": [
      "floor_over",
      "cf",
      "floor_tile"
     ],
     "labels": {
      "floor_over": "フローリング",
      "cf": "CF",
      "floor_tile": "フロアタイル"
     }
    }
   ],
   "main": true
  },
  {
   "id": "wa",
   "name": "和室",
   "icon": "🎋",
   "defaultTatami": 6,
   "parts": [
    {
     "name": "どうする？",
     "exclusive": true,
     "items": [
      "tatami_omote",
      "wa_yo_shin",
      "wa_yo_o"
     ],
     "labels": {
      "tatami_omote": "表替え（和室残し）",
      "wa_yo_shin": "洋室化（真壁のまま）※要確認",
      "wa_yo_o": "洋室化（大壁にする）※要確認"
     }
    },
    {
     "name": "洋室化するときの床",
     "exclusive": true,
     "items": [
      "floor_over",
      "cf",
      "floor_tile"
     ],
     "labels": {
      "floor_over": "フローリング",
      "cf": "CF",
      "floor_tile": "フロアタイル"
     }
    }
   ],
   "note": "既存は基本「真壁」（柱が壁の表面に見えている）。洋室化は、施工後に真壁のまま（ベニヤ仕上げ）にするか、大壁（柱を隠してボード仕上げ）にするかを選びます",
   "askTatami": true
  },
  {
   "id": "stairs",
   "name": "階段",
   "icon": "🪜",
   "defaultTatami": 2,
   "parts": [
    {
     "items": [
      "st_tesuri",
      "st_paint",
      "st_cf",
      "st_nonslip"
     ],
     "labels": {
      "st_tesuri": "手すり",
      "st_paint": "塗装",
      "st_cf": "CF",
      "st_nonslip": "ノンスリップ"
     }
    }
   ]
  }
 ],
 "exterior": [
  {
   "id": "paint",
   "name": "外壁塗装",
   "icon": "🎨",
   "exclusive": true,
   "note": "どれか1つを選択。足場代はすべて含みます",
   "items": [
    "ext_wall",
    "ext_wall_roof",
    "ext_wash"
   ]
  },
  {
   "id": "gaikou",
   "name": "外構",
   "icon": "🌳",
   "items": [
    "carport_rm",
    "gate_rm",
    "weed_sheet",
    "cut_tree",
    "root_rm",
    "stone_rm",
    "shed_rm",
    "nureen_rm"
   ]
  }
 ],
 "inFull": {
  "kc_same": true,
  "kc_move": {
   "keep": "sb_opt_kitchen_move"
  },
  "wc_swap": true,
  "ub_from_zairai": true,
  "ub_from_ub": true,
  "ws_same": true,
  "laundry_new": true
 },
 "trades": [
  {
   "id": "t01",
   "name": "解体",
   "items": [
    "od_demo"
   ]
  },
  {
   "id": "t02",
   "name": "設備",
   "items": [
    "sb_toilet",
    "sb_wash",
    "sb_laundry_drain",
    "sb_laundry_faucet",
    "sb_kitchen_asm",
    "sb_bath_pipe",
    "sb_kitchen_pipe",
    "sb_heater",
    "sb_bath_doma",
    "sb_opt_kitchen_move",
    "sb_opt_bath_hatsuri",
    "sb_full",
    "kc_same",
    "kc_move",
    "wc_swap",
    "ub_from_zairai",
    "ub_from_ub",
    "ub_expand",
    "ws_same",
    "ws_move",
    "laundry_new",
    "kitchen",
    "kitchen_faucet",
    "bath_zairai_ub",
    "bath_ub",
    "bath_fan",
    "toilet",
    "washstand",
    "od_jk_pump",
    "od_jk_clean",
    "od_jk_remove",
    "od_sewer",
    "sb_onetouch",
    "gas_lp",
    "od_jk_blower"
   ]
  },
  {
   "id": "t03",
   "name": "電気",
   "items": [
    "dk_outlet_full",
    "dk_sleeve",
    "dk_circuit_bathfan",
    "dk_circuit_ac",
    "dk_tv",
    "dk_kitchen_duct",
    "dk_kitchen_wiring",
    "dk_bath_duct",
    "dk_opt_bath_hole",
    "dk_bath_wiring",
    "dk_intercom",
    "dk_heater_remote",
    "dk_panel",
    "dk_light",
    "dk_full",
    "ac_outlet",
    "od_switch",
    "od_panel",
    "od_fan",
    "od_intercom",
    "od_antenna",
    "od_aircon",
    "dk_fan_new"
   ]
  },
  {
   "id": "t04",
   "name": "大工",
   "items": [
    "floor_over",
    "door_replace",
    "level",
    "habaki",
    "mawari_swap",
    "mawaribuchi",
    "st_tesuri",
    "window_swap",
    "window_close",
    "getabako",
    "kamachi",
    "bath_door",
    "od_carp"
   ]
  },
  {
   "id": "t05",
   "name": "内装",
   "items": [
    "cloth",
    "cf",
    "floor_tile",
    "floor_choshaku",
    "st_cf",
    "st_nonslip",
    "window_dinoc",
    "fukinuke",
    "toilet_interior",
    "wash_interior",
    "oshiire_cf",
    "oshiire_over",
    "od_interior"
   ]
  },
  {
   "id": "t06",
   "name": "クリーニング",
   "items": [
    "window_clean",
    "cl_house"
   ]
  },
  {
   "id": "t07",
   "name": "塗装",
   "items": [
    "habaki_paint",
    "mawari_paint",
    "window_paint",
    "st_paint",
    "ext_wall",
    "ext_wall_roof",
    "ext_wash",
    "aku",
    "od_paint",
    "pt_inner"
   ]
  },
  {
   "id": "t08",
   "name": "足場",
   "items": []
  },
  {
   "id": "t09",
   "name": "外構",
   "items": [
    "carport_rm",
    "gate_rm",
    "weed_sheet",
    "cut_tree",
    "root_rm",
    "stone_rm",
    "shed_rm",
    "nureen_rm"
   ]
  },
  {
   "id": "t10",
   "name": "鍵交換",
   "items": [
    "key",
    "od_key_cyl",
    "od_key_dim",
    "od_key_back",
    "od_key_room",
    "od_key_copy"
   ]
  },
  {
   "id": "t11",
   "name": "和室",
   "items": [
    "tatami_omote",
    "wa_yo_shin",
    "wa_yo_o",
    "okabe",
    "veneer_cw",
    "veneer_c",
    "yuka_gumi",
    "fusuma",
    "shoji"
   ]
  },
  {
   "id": "t12",
   "name": "木材",
   "items": [
    "od_lumber",
    "od_flooring",
    "od_habaki",
    "od_mawari",
    "od_door",
    "od_plywood",
    "od_zosaku"
   ]
  },
  {
   "id": "t13",
   "name": "照明",
   "items": [
    "light",
    "od_ceiling",
    "od_downlight",
    "od_porch"
   ]
  },
  {
   "id": "t14",
   "name": "建材",
   "items": [
    "genkan_door",
    "od_cloth",
    "od_cf",
    "od_board",
    "od_insul",
    "od_tatami",
    "od_sash",
    "od_siding"
   ]
  },
  {
   "id": "t15",
   "name": "雑工事",
   "items": [
    "knob",
    "od_misc",
    "od_manage"
   ]
  },
  {
   "id": "gomi_out",
   "name": "ゴミ出し",
   "manual": true,
   "items": []
  },
  {
   "id": "gomi_fee",
   "name": "ゴミ処分費",
   "manual": true,
   "items": []
  },
  {
   "id": "overhead",
   "name": "諸経費",
   "manual": true,
   "items": []
  }
 ],
 "costEnc": {
  "v": 1,
  "salt": "tFiy0qmma8CfEn11Vd3VvQ==",
  "iv": "1B/lwUsGclJfePOt",
  "data": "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"
 }
};
