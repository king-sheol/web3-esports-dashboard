import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import csv
import os

os.chdir(os.path.dirname(os.path.abspath(__file__)))

# === NORMALIZED DATASET (updated 2026-03-18) ===

headers = [
    "Блок", "Игра", "Официальный сайт", "Статус 2026", "Аудитория",
    "Жанр", "Блокчейн", "Киберспорт-потенциал", "Турниры/Призовые",
    "Мобильная версия", "Токен/Экономика", "Разработчик",
    "Инвестиции", "Платформы", "Комментарий", "Источник", "Дата сбора"
]

data = [
    # === БЛОК A — Живые игры с аудиторией (Live/EA с реальными игроками) ===
    [
        "A", "Off The Grid", "https://gameoffthegrid.com", "Early Access",
        "14M+ уникальных пользователей; 571K DAU; Steam пик 15K concurrent (дек 2025); 2.5M ежедневных транзакций; Steam текущий ~7.6K online",
        "Battle Royale / Extraction", "Avalanche (GUNZ subnet)", "Очень высокий",
        "Формальных турниров пока нет, но AAA-уровень и масштаб аудитории создают фундамент для киберспорта",
        "Нет", "GUN", "Gunzilla Games",
        "Крупные раунды (сумма не раскрыта)", "PC (Steam/Epic), PS5, Xbox Series X/S, GeForce NOW",
        "Единственная AAA Web3 игра на консолях. 150 игроков BR + 60-player Extraction Royale. Режиссёр Нил Бломкамп. Кроссплей. Steam 62% положительных. Высочайший стриминг-потенциал: зрелищность + мультиплатформа.",
        "ActivePlayer.io, SteamDB, GAM3S.GG, Wikipedia", "2026-03-18"
    ],
    [
        "A", "Parallel TCG", "https://parallel.life", "Live",
        "~5K DAU (оценка по турнирной активности); PRIME $4-7M daily volume",
        "TCG", "Ethereum / Base", "Очень высокий",
        "Parallel League S2: Majors $75K, Minors $10K, Opens $2.5K. World Championship S1: $250K+$500K. Сезонная лига ~$4M суммарно",
        "iOS/Android — Q1 2026", "PRIME", "Parallel Studios (Echelon)",
        "Не раскрыто", "PC, Mobile (Q1 2026)",
        "Самая развитая киберспорт-инфраструктура в Web3. Полноценная лига Majors/Minors/Opens. 5 фракций, 40-карточные деки. Матчи короткие, зрелищные. Upcoming: AI Parallel Colony.",
        "ChainPlay.gg, GAM3S.GG, BlockchainGamer.biz", "2026-03-18"
    ],
    [
        "A", "Pixels", "https://www.pixels.xyz", "Live",
        "1M+ DAU (март 2026); #1 блокчейн-игра по числу игроков; PIXEL +193% за 24ч",
        "Farming MMO / Social", "Ronin", "Низкий",
        "Нет соревновательных турниров — farming/social формат",
        "Web-based (мобильный браузер)", "PIXEL", "Pixels Inc.",
        "Не раскрыто", "Web (все платформы через браузер)",
        "Крупнейшая Web3 игра по DAU. Chapter 3: combat + Exploration Realms. Не соревновательная, но демонстрирует масштаб Web3 гейминга. VIP подписка для заработка. Стриминг: казуальный фарминг-контент.",
        "pixels.xyz, DappRadar, BingX", "2026-03-18"
    ],
    [
        "A", "Splinterlands", "https://splinterlands.com", "Live",
        "141K UAW за 30 дней (DappRadar); пик 350K DAU (2022); пик 520K UAW/неделю (2021)",
        "TCG / Auto-battler", "Hive", "Средний",
        "Ранкед-лиги, сезонные турниры, SPS стейкинг-награды",
        "Web-based + мобильное приложение (iOS, Android)", "SPS, DEC", "Splinterlands LLC",
        "Не раскрыто", "Web (все платформы), Mobile app",
        "Ветеран Web3 TCG. 141K UAW — один из лидеров по активности. Автоматические битвы. Большое сообщество, но активность снизилась с пиков 2021-22. Стриминг: нишевый.",
        "DappRadar, CryptoSlate, CryptoPotato", "2026-03-18"
    ],
    [
        "A", "Axie Infinity", "https://axieinfinity.com", "Live",
        "88K DAU (авг 2024); 129K daily active addresses (янв 2025); 1.5M зарегистрированных; пик 2.7M DAU (2021)",
        "PvP / TCG / Auto-battler", "Ronin / Ethereum", "Средний",
        "Сезонные турниры Axie Origins/Classic. Axie World Cup в планах. Esports-режим. Новые игры: Atia's Legacy (Q1 2026)",
        "Да (Android, iOS)", "AXS, SLP", "Sky Mavis",
        "$150M+ (a16z lead)", "PC, Mobile (Android/iOS), Web",
        "Пионер P2E с культовым статусом. Аудитория упала на 90%+ с пика. $4M treasury revenue в 2024. Расширение IP: racing, fighting, MMORPG. Для стриминга: бренд известен, но геймплей устарел.",
        "ActivePlayer.io, Tiger Research, CoinMarketCap", "2026-03-18"
    ],
    [
        "A", "Shrapnel", "https://www.shrapnel.com", "Early Access (Steam, 12.03.2026)",
        "Steam: 206 отзывов, 39% положительных (Mostly Negative); пик ~250 concurrent",
        "FPS (4v4 Extraction)", "Avalanche (subnet)", "Высокий (потенциал), но проблемы",
        "Нет формальных турниров",
        "Нет", "SHRAP", "Neon Machine (ex-HBO, Xbox, EA ветераны)",
        "$37M+", "PC (Steam)",
        "UE5 extraction shooter 4v4 Stockpile. UGC: игроки создают и минтят предметы как NFT. Запуск EA 12.03.2026 прошёл тяжело — низкий онлайн, негативные отзывы. 4v4 формат идеален для киберспорта, но нужно исправить геймплей.",
        "Steam, CoinGecko, GAM3S.GG", "2026-03-18"
    ],
    [
        "A", "Wildcard", "https://www.wildcardgame.com", "Early Access (Steam)",
        "75K wishlists перед запуском; точные DAU не раскрыты",
        "MOBA / Card Arena (2v2, 1v1)", "Отдельный Web3 metagame (Wildclash)", "Очень высокий",
        "Wildcard Fantasy League на WC-токенах. Season 1 с 1v1 фокусом. Esports-платформа Thousands",
        "Нет", "WC (airlock, ещё не торгуется)", "Playful Studios (The Wildcard Alliance)",
        "$46M", "PC (Steam)",
        "Web2 игра с Web3 metagame — уникальная модель. MOBA+TCG гибрид. Изначально строится как киберспорт-тайтл. Fantasy League спонсирует персонажей. Короткие матчи, высокий скилл-кап.",
        "BlockchainGamer.biz, VentureBeat, EsportsInsider", "2026-03-18"
    ],
    [
        "A", "Illuvium", "https://illuvium.io", "Open Beta (Overworld + Arena)",
        "Малое DAU (10-50 в очереди в off-peak); трафик illuvium.io +68% month-over-month; рост после открытия API данных",
        "Auto-battler / RPG / Overworld", "Ethereum / Immutable X", "Высокий",
        "IPL (Illuvium Pro League): сезон 2025, World Championship дек 2025. Risk-to-Earn Deathmatch в разработке",
        "Нет", "ILV", "Illuvium DAO",
        "Treasury: $4.9M stablecoins", "PC, Mac",
        "AAA-графика auto-battler. Patch 0.4.2 (фев 2026): 40 новых линеек оружия, миссии. MMO playtest ожидается середина 2026. IPL — первая проф. лига. Treasury тает ($6K/нед продажи ILV). Критическая точка — нужен рост до исчерпания средств.",
        "Illuvium.io, Scoriox, SimilarWeb", "2026-03-18"
    ],
    [
        "A", "Gods Unchained", "https://godsunchained.com", "Live",
        "GODS $8-12M daily trading volume; ~107 DAU кошельков (DappRadar); $178M+ обменено карт исторически",
        "TCG", "Ethereum / Immutable X", "Средний",
        "Weekend Ranked с наградами, ранкед-сезоны",
        "Да (Android, iOS)", "GODS", "Immutable",
        "Immutable: $200M+ total funding", "PC, Web, Mobile (Android/iOS)",
        "Качественная TCG уровня Hearthstone. Бывший директор MTG:Arena ведёт разработку. Аудитория катастрофически упала (107 DAU кошельков), но торговый объём высок. Мобильная версия расширяет охват.",
        "DappRadar, CryptoNews, GodsUnchained.com", "2026-03-18"
    ],
    [
        "A", "Citizen Conflict", "https://citizenconflict.com", "Early Access",
        "200K+ пользователей экосистемы QORPO; 30+ гейминг-гильдий; точные DAU не раскрыты",
        "Hero Shooter (5v5)", "Ethereum / BNB (QORPO / TOY Chain)", "Высокий",
        "$10K призовой пул — первый Web3 киберспорт-турнир от QORPO",
        "Нет", "QORPO", "QORPO Game Studio (90+ разработчиков)",
        "Не раскрыто", "PC (Epic Games Store)",
        "UE5 hero shooter с Hunger Games-механикой: зрители влияют на исход. Takeover mode. Wallet abstraction скрывает блокчейн от игроков. Стриминг: зрители могут участвовать — уникальная фича.",
        "CoinTelegraph, GAM3S.GG, DappRadar", "2026-03-18"
    ],
    [
        "A", "Evermoon", "https://evermoon.games", "Live",
        "11.3K DAU кошельков (DappRadar); +832% рост",
        "MOBA (5v5)", "N/A", "Высокий",
        "Данных о турнирах нет",
        "Да (основная мобильная платформа)", "N/A", "Evermoon Games",
        "Не раскрыто", "Mobile",
        "MOBA на блокчейне с взрывным ростом DAU (+832%). MOBA — доказанный киберспорт-жанр. Мобильный формат расширяет охват (Mobile Legends, Wild Rift аудитория). Если рост продолжится — первая крупная Web3 MOBA.",
        "DappRadar", "2026-03-18"
    ],
    [
        "A", "Sorare", "https://sorare.com", "Live",
        "Крупнейшая Web3 fantasy sports платформа; точные DAU не раскрыты",
        "Fantasy Sports / Card", "Ethereum (StarkEx)", "Средний",
        "Еженедельные турниры с призами в ETH и картах",
        "Да (iOS, Android)", "Нет нативного токена", "Sorare",
        "$680M (SoftBank lead, $4.3B оценка)", "Web, iOS, Android",
        "Лицензии NBA, MLB, Premier League. Не классический киберспорт, но fantasy-формат привлекает спортивную аудиторию. Крупнейшие инвестиции в Web3 гейминге.",
        "DappRadar, PlayToEarn", "2026-03-18"
    ],
    [
        "A", "Cambria: Duel Arena", "https://cambriagame.com", "Live",
        "66 DAU кошельков (DappRadar); $24.3K объём/24ч",
        "PvP MMORPG / Arena", "Ronin", "Высокий",
        "$1.7M призовой пул Season 3 — один из крупнейших в Web3",
        "Нет", "N/A", "N/A",
        "Не раскрыто", "PC, Web",
        "Risk-to-earn PvP. Крупнейший призовой пул среди Web3 MMORPG ($1.7M). Малый DAU, но хардкорная ниша. Высокие ставки = напряжённый стриминг.",
        "DappRadar, BlockchainGamer.biz", "2026-03-18"
    ],
    [
        "A", "Big Time", "https://bigtime.gg", "Open Beta",
        "Точные DAU не раскрыты; Android-версия запущена",
        "Action RPG / MMO (PvE + PvP)", "Ethereum", "Средний",
        "Нет формальных турниров",
        "Да (Android)", "BIGTIME", "Big Time Studios",
        "$21M+", "PC, Android",
        "Action RPG с мультиплеером и time-travel. Не чисто PvP, но соревновательные элементы есть. Android расширяет охват.",
        "PlayToEarn", "2026-03-18"
    ],

    # === БЛОК B — Релизятся/усиливаются в 2026 ===
    [
        "B", "EVE Frontier", "https://evefrontier.com", "Alpha / Закрытый тест",
        "~2K DAU в тестах (оценка); EVE Online бренд — миллионы игроков IP",
        "PvP Sandbox / Space MMO", "Sui", "Очень высокий",
        "EVE Online: 20+ лет киберспорт-истории, Alliance Tournaments, эпические PvP-сражения на тысячи игроков",
        "Нет", "N/A", "CCP Games",
        "$40M", "PC",
        "Блокчейн-спинофф EVE Online. CCP Games — AAA-студия. Sui blockchain. Запуск конец 2026. PvP sandbox с on-chain экономикой. EVE IP привлечёт хардкорную аудиторию. Стриминг: эпические космические битвы, политические интриги.",
        "BlockchainGamer.biz, TheBlock", "2026-03-18"
    ],
    [
        "B", "MapleStory Universe (MapleStory N)", "https://maplestoryn.nexon.com", "Closed Beta / Live (частично)",
        "1.7M+ NFT scrolls заминтчено; 300K+ за первые 12 часов; огромное комьюнити MapleStory",
        "MMORPG", "Avalanche (Henesys L1)", "Средний",
        "Киберспорт не анонсирован; PvP Guild Wars возможны",
        "12+ мобильных и веб-приложений запланированы на Q1 2026", "NXPC", "Nexpace (Nexon)",
        "$100M от Nexon", "PC, Mobile/Web (12+ apps в разработке)",
        "Nexon ($100M бюджет) выводит культовую MapleStory в Web3. 1.7M минтов = огромный интерес. Gear/items как NFT. Не чисто соревновательная, но масштаб бренда и аудитории уникален. Henesys — собственный L1 на Avalanche.",
        "PlayToEarn, GAM3S.GG, EsportsInsider", "2026-03-18"
    ],
    [
        "B", "Star Atlas", "https://staratlas.com", "Alpha (SAGE Labs live)",
        "~1.5K DAU (SAGE Labs браузерная версия); $220M+ выручки (заявлено, без VC)",
        "Space MMO / Strategy / FPS", "Solana", "Высокий",
        "HoloSim S2: $25K в ассетах. Турниры планируются с запуском AAA-версии",
        "Нет", "ATLAS, POLIS", "ATMTA Inc.",
        "$220M+ revenue (self-funded via token sales)", "PC",
        "Амбициозная UE5 космическая MMO. Ship-to-ship + FPS combat. $220M revenue без VC — уникально. SAGE Labs — промежуточный продукт. AAA-версия в разработке. Если запустят — визуально впечатляющая космическая MMO.",
        "TheBlock, StarAtlas.com, PlayToEarn", "2026-03-18"
    ],
    [
        "B", "Might & Magic: Fates", "https://mightandmagic.ubi.com", "В разработке",
        "P2E Score 1405 (+26.6%); пре-регистрация открыта",
        "TCG / PvP", "Immutable X", "Высокий",
        "Турниры ожидаются после запуска",
        "Да (Android, iOS запланированы)", "N/A", "Ubisoft",
        "Ubisoft — AAA publisher", "PC, Mobile (планируется)",
        "TCG от Ubisoft на IP Might & Magic + Immutable X. Крупный издатель + культовая франшиза. P2E Score растёт. TCG жанр доказал киберспорт-пригодность. Бренд привлечёт традиционных геймеров.",
        "PlayToEarn", "2026-03-18"
    ],
    [
        "B", "Matr1x Fire", "https://matr1x.io", "Alpha / Playtest",
        "Закрытые тесты; ориентирован на азиатский рынок",
        "FPS / Mobile Shooter", "N/A", "Высокий",
        "Турниры ожидаются",
        "Да (мобильная версия — основная платформа)", "FIRE", "Matr1x",
        "Не раскрыто", "Mobile, PC",
        "Мобильный FPS с Web3. Азиатский рынок — крупнейший для мобильных шутеров (PUBG Mobile, CoD Mobile). FPS на мобилках собирает огромную аудиторию. Если качество на уровне — большой потенциал.",
        "BlockchainGamer.biz", "2026-03-18"
    ],
    [
        "B", "Hero Lane Wars", "https://herolanewars.com", "Alpha",
        "P2E Score 1781 (+10.8%) — #4 на PlayToEarn",
        "MOBA / Tower Defense", "Solana", "Высокий",
        "Турниры не анонсированы",
        "Да (Android, iOS)", "N/A", "N/A",
        "Не раскрыто", "Mobile (Android, iOS), Web, PC",
        "MOBA + Tower Defense гибрид на Solana. Высокий P2E Score (#4). Мобильная доступность + MOBA механики. Tower Defense добавляет стратегическую глубину.",
        "PlayToEarn", "2026-03-18"
    ],
    [
        "B", "Elympics Platform", "https://www.elympics.ai", "Live (платформа)",
        "Платформа для Web3 соревновательных игр; конкретные DAU зависят от игр",
        "Competitive Gaming Platform", "N/A", "Очень высокий",
        "Платформа для создания, хостинга и монетизации соревновательных Web3 игр с token rewards",
        "Зависит от конкретной игры", "N/A", "Elympics",
        "Не раскрыто", "Web, Mobile",
        "Инфраструктурная платформа для Web3 киберспорта. All-in-one: build, host, monetize competitive games. Zero-sum economies. Не игра сама по себе, но критическая инфраструктура для Web3 esports.",
        "Elympics.ai, EsportsInsider", "2026-03-18"
    ],
    [
        "B", "Call of Myth", "https://callofmyth.com", "Live / Tournament phase",
        "Данные не раскрыты; $1M турнир привлёк внимание",
        "TCG / Card Battler", "Immutable zkEVM", "Высокий",
        "$1M призовой пул — крупнейший бесплатный турнир в Web3 истории (окт 2025). 100% free entry, merit-based",
        "N/A", "N/A", "N/A",
        "Не раскрыто", "N/A",
        "Исторический $1M бесплатный турнир в Web3. Immutable zkEVM = gas-free. Меритократическая модель. Если продолжат такие призовые — серьёзный киберспорт-потенциал.",
        "CoinTribune, PlayToEarn", "2026-03-18"
    ],
]

# === Removed games (shut down): ===
# - Nyan Heroes — shut down May 2025 (funding issues)
# - DEADROP / Midnight Society — shut down Jan 2025
# - Ember Sword — shut down 2025
# - Champions Ascension — shut down 2025
# - Blast Royale — shut down 2025

# === GENERATE CSV ===
with open("data.csv", "w", newline="", encoding="utf-8-sig") as f:
    writer = csv.writer(f)
    writer.writerow(headers)
    writer.writerows(data)

print(f"CSV: {len(data)} rows written to data.csv")

# === GENERATE XLSX ===
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Web3 Games Esports 2026"

# Header styling
header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="2B579A", end_color="2B579A", fill_type="solid")
header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Block fills
block_a_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
block_b_fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")
light_fill_a = PatternFill(start_color="F1F8E9", end_color="F1F8E9", fill_type="solid")
light_fill_b = PatternFill(start_color="E8EAF6", end_color="E8EAF6", fill_type="solid")

# Esports potential colors
esports_colors = {
    "Очень высокий": PatternFill(start_color="1B5E20", end_color="1B5E20", fill_type="solid"),
    "Высокий": PatternFill(start_color="388E3C", end_color="388E3C", fill_type="solid"),
    "Высокий (потенциал), но проблемы": PatternFill(start_color="F57F17", end_color="F57F17", fill_type="solid"),
    "Средний": PatternFill(start_color="FFA000", end_color="FFA000", fill_type="solid"),
    "Низкий": PatternFill(start_color="D32F2F", end_color="D32F2F", fill_type="solid"),
}
esports_font = Font(bold=True, color="FFFFFF")

# Write headers
for col_idx, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col_idx, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment

# Write data rows
for row_idx, row_data in enumerate(data, 2):
    block = row_data[0]
    for col_idx, value in enumerate(row_data, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=value)
        cell.alignment = Alignment(wrap_text=True, vertical="top")

        if block == "A":
            cell.fill = light_fill_a if row_idx % 2 == 0 else block_a_fill
        else:
            cell.fill = light_fill_b if row_idx % 2 == 0 else block_b_fill

    # Esports potential coloring (column 8)
    esports_val = row_data[7]
    esports_cell = ws.cell(row=row_idx, column=8)
    if esports_val in esports_colors:
        esports_cell.fill = esports_colors[esports_val]
        esports_cell.font = esports_font

# Column widths
col_widths = {
    'A': 6, 'B': 22, 'C': 30, 'D': 20, 'E': 40,
    'F': 22, 'G': 22, 'H': 20, 'I': 45,
    'J': 15, 'K': 15, 'L': 22, 'M': 25,
    'N': 28, 'O': 55, 'P': 32, 'Q': 12
}
for col_letter, width in col_widths.items():
    ws.column_dimensions[col_letter].width = width

# Auto-filter and freeze
ws.auto_filter.ref = ws.dimensions
ws.freeze_panes = "A2"

# Row height
for row_idx in range(2, ws.max_row + 1):
    ws.row_dimensions[row_idx].height = 85

# === BLOCK SEPARATOR ROW ===
# Find where Block B starts and insert a visual separator
block_b_start = None
for row_idx, row_data in enumerate(data, 2):
    if row_data[0] == "B" and block_b_start is None:
        block_b_start = row_idx
        break

# === METADATA SHEET ===
ws_meta = wb.create_sheet("Metadata")
ws_meta.append(["Property", "Value"])
ws_meta.append(["Topic", "Web3/Blockchain Games with Esports Potential (2026)"])
ws_meta.append(["Collection Date", "2026-03-18"])
ws_meta.append(["Total Records", len(data)])
ws_meta.append(["Block A (Live)", sum(1 for r in data if r[0] == "A")])
ws_meta.append(["Block B (Upcoming)", sum(1 for r in data if r[0] == "B")])
ws_meta.append(["Shut Down Games (excluded)", "Nyan Heroes, DEADROP, Ember Sword, Champions Ascension, Blast Royale"])
ws_meta.append([])
ws_meta.append(["Source", "Reliability", "Data Type"])
sources_meta = [
    ["DappRadar", "High", "On-chain DAU wallets, transactions, volume (60+ chains)"],
    ["ActivePlayer.io", "Medium-High", "Player count estimates, live statistics"],
    ["SteamDB / Steam", "High", "Concurrent players, reviews, peak data"],
    ["PlayToEarn.com", "Medium-High", "P2E scoring, game aggregation, status tracking"],
    ["ChainPlay.gg", "Medium", "Rankings, token/NFT details, genre filtering"],
    ["BlockchainGamer.biz", "High", "Industry news, Top-50 lists, verified data"],
    ["GAM3S.GG", "Medium-High", "Game profiles, news, community data"],
    ["CoinTelegraph / CoinDesk", "High", "Industry news, tournament announcements"],
    ["EsportsInsider", "High", "Esports-specific analysis and rankings"],
    ["Tiger Research", "Medium", "Deep-dive analytics on specific projects"],
]
for s in sources_meta:
    ws_meta.append(s)

# Style metadata
for cell in ws_meta[1]:
    cell.font = Font(bold=True)
row_9 = ws_meta[9]
if row_9:
    for cell in row_9:
        cell.font = Font(bold=True)

ws_meta.column_dimensions['A'].width = 30
ws_meta.column_dimensions['B'].width = 15
ws_meta.column_dimensions['C'].width = 65

# === SUMMARY SHEET ===
ws_sum = wb.create_sheet("Summary")
summary_data = [
    ["Метрика", "Значение"],
    ["Всего игр в таблице", len(data)],
    ["Блок A (Live/EA)", sum(1 for r in data if r[0] == "A")],
    ["Блок B (Upcoming 2026)", sum(1 for r in data if r[0] == "B")],
    ["Очень высокий киберспорт", sum(1 for r in data if r[7] == "Очень высокий")],
    ["Высокий киберспорт", sum(1 for r in data if "Высокий" in r[7] and "Очень" not in r[7])],
    ["Средний киберспорт", sum(1 for r in data if r[7] == "Средний")],
    ["Низкий киберспорт", sum(1 for r in data if r[7] == "Низкий")],
    [],
    ["Жанр", "Количество"],
]

# Genre count
genres = {}
for r in data:
    genre = r[5].split("/")[0].strip()
    genres[genre] = genres.get(genre, 0) + 1
for g, c in sorted(genres.items(), key=lambda x: -x[1]):
    summary_data.append([g, c])

summary_data.append([])
summary_data.append(["Блокчейн", "Количество"])
chains = {}
for r in data:
    chain = r[6].split("/")[0].strip().split("(")[0].strip()
    if chain and chain != "N/A":
        chains[chain] = chains.get(chain, 0) + 1
for ch, c in sorted(chains.items(), key=lambda x: -x[1]):
    summary_data.append([ch, c])

for row in summary_data:
    ws_sum.append(row)

for cell in ws_sum[1]:
    cell.font = Font(bold=True)
ws_sum.column_dimensions['A'].width = 30
ws_sum.column_dimensions['B'].width = 15

wb.save("data.xlsx")
print(f"XLSX: {len(data)} rows written to data.xlsx (3 sheets)")

block_a = sum(1 for r in data if r[0] == "A")
block_b = sum(1 for r in data if r[0] == "B")
print(f"Block A (Live): {block_a} games")
print(f"Block B (Upcoming 2026): {block_b} games")
print("Files generated: data.csv, data.xlsx")
