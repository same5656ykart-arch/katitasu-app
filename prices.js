// ============================================================
// アプリ用 単価ファイル（客出し単価＋暗号化した原価）
// ※ tools/build_prices.py（Excelから）または アプリの原価マスター画面から生成します。
//    手で直さないでください。原価は合言葉がないと読めません。
//    生成日: 2026-12-21
// ============================================================
window.PRICE_TABLE = {
 "version": 8,
 "generatedAt": "2026-12-21",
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
   "note": "※要確認：4mmベニヤ代が未計上（単価未定のため0円で計算）。ベニヤ単価が決まり次第更新"
  },
  "wa_yo_o": {
   "name": "和室→洋室化（大壁にする・ボード仕上げ） ※要確認",
   "unit": "一式",
   "price": 146700,
   "note": "※要確認：4mmベニヤ代が未計上（単価未定のため0円で計算）。ベニヤ単価が決まり次第更新"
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
   "note": "既存は基本「真壁」（柱が壁の表面に見えている）。洋室化は、施工後に真壁のまま（ベニヤ仕上げ）にするか、大壁（柱を隠してボード仕上げ）にするかを選びます"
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
  "salt": "QTTEkUIk/7BE4qJ/E5gO/g==",
  "iv": "/CQCkx1umZ2lGLZs",
  "data": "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"
 }
};
