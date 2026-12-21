// ============================================================
// アプリ用 単価ファイル（客出し単価＋暗号化した原価）
// ※ tools/build_prices.py（Excelから）または アプリの原価マスター画面から生成します。
//    手で直さないでください。原価は合言葉がないと読めません。
//    生成日: 2026-12-21
// ============================================================
window.PRICE_TABLE = {
 "version": 7,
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
   "price": 138600
  },
  "veneer_cw": {
   "name": "天井＋壁 4mmベニア増し張り（砂壁の場合）",
   "unit": "一式",
   "note": "既存が砂壁なら、真壁のまま／和室のままクロスを張る場合に必要。大壁化する場合は不要",
   "price": 96400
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
   "price": 68700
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
   "price": 482000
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
   "price": 30200
  },
  "sb_opt_bath_hatsuri": {
   "name": "【オプション】浴室拡張に伴う基礎ハツリなど（追加）",
   "unit": "一式",
   "price": 18100
  },
  "dk_outlet_full": {
   "name": "コンセント・スイッチ交換（フル）",
   "unit": "一式",
   "price": 96400
  },
  "dk_sleeve": {
   "name": "スリーブキャップ交換",
   "unit": "一式",
   "price": 12100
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
   "price": 12100
  },
  "dk_kitchen_duct": {
   "name": "キッチン交換に伴うダクト接続・延長",
   "unit": "一式",
   "price": 7300
  },
  "dk_kitchen_wiring": {
   "name": "キッチン交換に伴う手元灯・レンジフード・コンセントの切り回し",
   "unit": "一式",
   "price": 18100
  },
  "dk_bath_duct": {
   "name": "浴室交換に伴うダクト接続・延長",
   "unit": "一式",
   "price": 7300
  },
  "dk_opt_bath_hole": {
   "name": "【オプション】浴室ダクトの穴あけ（追加）",
   "unit": "一式",
   "price": 6100
  },
  "dk_bath_wiring": {
   "name": "浴室交換に伴う照明・リモコン・電源の配線工事",
   "unit": "一式",
   "price": 30200
  },
  "dk_intercom": {
   "name": "インターホン交換（移設費含む）",
   "unit": "一式",
   "price": 9700
  },
  "dk_heater_remote": {
   "name": "給湯器リモコン取り付け（キッチン・浴室。移設費・浴室コーキング含む）",
   "unit": "一式",
   "price": 8500
  },
  "dk_panel": {
   "name": "分電盤交換（材工・移設費含む）",
   "unit": "一式",
   "price": 42200
  },
  "dk_light": {
   "name": "照明取り付け及び配線",
   "unit": "一式",
   "price": 24100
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
   "price": 102500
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
   "price": 18100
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
   "price": 16900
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
  "salt": "/s+nHi24yCWnCpwTSKMjUQ==",
  "iv": "bd5qMb7U0tFYAq5+",
  "data": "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"
 }
};
