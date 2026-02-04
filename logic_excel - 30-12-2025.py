import json
import os
import re
from datetime import datetime
import openpyxl
import colorsys
import openpyxl
from openpyxl.styles import PatternFill

def adjust_brightness(hex_color, factor):
    """
    Điều chỉnh độ sáng của màu Hex.
    factor > 1: Làm sáng (Lighter)
    factor < 1: Làm tối (Darker)
    """
    if not hex_color:
        return None
    
    # Xử lý hex có hoặc không có #
    hex_color = hex_color.lstrip('#')
    
    # Convert Hex -> RGB
    try:
        r, g, b = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
    except ValueError:
        return None
    
    # Convert RGB -> HLS
    h, l, s = colorsys.rgb_to_hls(r/255.0, g/255.0, b/255.0)
    
    # Điều chỉnh Lightness (L)
    if factor > 1: # Làm sáng: Tăng L về phía 1.0
        l = l + (1.0 - l) * (1.0 - 1.0/factor)
    else: # Làm tối: Giảm L về phía 0.0
        l = l * factor
        
    l = max(0.0, min(1.0, l))
    
    # Convert HLS -> RGB
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    
    # Convert RGB -> Hex
    return f"{int(r*255):02X}{int(g*255):02X}{int(b*255):02X}"

# ========================================
# PASTEL COLOR PALETTE
# ========================================
PASTEL_COLORS = [
   "FFB3BA", "FFDFBA", "FFFFBA", "BAFFC9", "BAE1FF", "E6B3FF",
    "FFCCE5", "CCFFCC", "E0FFFF", "F0E68C", "E6E6FA", "FFF0F5",
    "D8BFD8", "FFDAB9", "B0E0E6", "F5DEB3", "98FB98", "AFEEEE",
    "FFC0CB", "D3D3D3",
]

# ========================================
# UTILITY FUNCTIONS (PRESERVED)
# ========================================
def convert_to_int(value):
    try:
        return int(re.sub(r'[,.]', '', str(value)))
    except (ValueError, TypeError):
        return 0

def to_float(value):
    try:
        if isinstance(value, str):
            value = value.replace(',', '.')
        return float(value)
    except (ValueError, TypeError):
        return 0.0

def is_float(value):
    try:
        float(str(value).replace(',', '.'))
        return True
    except (ValueError, TypeError):
        return False

def is_new_key(row_current, row_prev, side, position):
    if row_prev is None:
        return False
    current_key = row_current.get(f"Giá chờ {side} {position}")
    prev_keys = [row_prev.get(f"Giá chờ {side} {j+1}") for j in range(3)]
    return current_key not in prev_keys

def calculate_diff_for_side(rows, i, side):
    if i == 0:
        return [0] * 3

    prev_row = rows[i - 1]
    current_row = rows[i]
    diffs = []

    if current_row.get("Thay đổi bước giá") == 1:
        prev_prices = [to_float(prev_row.get(f"Giá chờ {side} {j+1}", "0")) for j in range(3)]
        prev_vols = [convert_to_int(prev_row.get(f"Chờ {side} {j+1}", 0)) for j in range(3)]

        for j in range(3):
            curr_price = to_float(current_row.get(f"Giá chờ {side} {j+1}", "0"))
            curr_vol = convert_to_int(current_row.get(f"Chờ {side} {j+1}", 0))

            matched_idx = -1
            for k, prev_price in enumerate(prev_prices):
                if abs(curr_price - prev_price) <= 0.001:
                    matched_idx = k
                    break

            if matched_idx != -1:
                prev_vol_same_index = convert_to_int(prev_row.get(f"Chờ {side} {matched_idx+1}", 0))
                diff = curr_vol - prev_vol_same_index
            else:
                diff = curr_vol

            diffs.append(diff)
        return diffs

    diffs = []
    for j in range(3):
        curr_vol = convert_to_int(current_row.get(f"Chờ {side} {j+1}", 0))
        prev_vol = convert_to_int(prev_row.get(f"Chờ {side} {j+1}", 0))
        diff = curr_vol - prev_vol
        diffs.append(diff)

    return diffs

def mark_price_change(all_rows):
    for i in range(1, len(all_rows)):
        change = False
        direction = None
        has_missing_data = False
        
        for side in ['mua', 'bán']:
            for pos in range(1, 4):
                curr_val = all_rows[i].get(f"Giá chờ {side} {pos}", "")
                if not curr_val:
                    has_missing_data = True
                    break
            if has_missing_data:
                break
        
        if not has_missing_data:
            for side in ['mua', 'bán']:
                for pos in range(1, 4):
                    prev_val = all_rows[i-1].get(f"Giá chờ {side} {pos}", "")
                    curr_val = all_rows[i].get(f"Giá chờ {side} {pos}", "")
                    if prev_val != curr_val and prev_val and curr_val:
                        change = True
                        try:
                            if to_float(curr_val) < to_float(prev_val):
                                direction = "decrease"
                            else:
                                direction = "increase"
                        except:
                            direction = "unknown"
                        break
                if change:
                    break
        
        if change:
            all_rows[i]["Thay đổi bước giá"] = 1
            all_rows[i]["price_direction"] = direction
    return all_rows

def detect_ban_quet_by_delta(all_rows, i, window=10, delta_threshold=0.05):
    if i < window:
        return False

    deltas = []
    for j in range(i - window, i):
        row = all_rows[j]
        gia_mua_1 = to_float(row.get("Giá chờ mua 1", 0))
        gia_ban_1 = to_float(row.get("Giá chờ bán 1", 0))
        if gia_mua_1 == 0 or gia_ban_1 == 0:
            continue
        delta = gia_ban_1 - gia_mua_1
        deltas.append(delta)

    if len(deltas) < 3:
        return False

    current_row = all_rows[i]
    current_delta = to_float(current_row.get("Giá chờ bán 1", 0)) - to_float(current_row.get("Giá chờ mua 1", 0))
    avg_prev_delta = sum(deltas) / len(deltas)
    
    if to_float(current_row.get("Giá chờ mua 1")) - to_float(all_rows[i-1].get("Giá chờ mua 1")) == 0:
        return False
    
    if current_delta - avg_prev_delta > delta_threshold:
        return True

    return False

# ========================================
# PRICE COLOR TRACKING
# ========================================
class PriceColorTracker:
    def __init__(self):
        self.price_color_map = {}
        self.color_index = 0
    
    def get_color_for_price(self, price_str):
        if not price_str or price_str == "":
            return None
        
        price_key = str(price_str).strip()
        
        if price_key in self.price_color_map:
            return self.price_color_map[price_key]
        
        color = PASTEL_COLORS[self.color_index % len(PASTEL_COLORS)]
        self.price_color_map[price_key] = color
        self.color_index += 1
        
        return color

# ========================================
# PRICE LIFECYCLE TRACKING (BÁC LỢI ALGORITHM)
# ========================================
# Logic mới:
# - Session START: Giá xuất hiện lần đầu bên CHỜ MUA
# - Session ALIVE: Giá tồn tại (dù ẩn hay hiện) bên Mua
# - Session DEAD: Giá xuất hiện bên CHỜ BÁN (death trigger)
# ========================================

class PriceLifecycleState:
    """
    State Machine cho vòng đời giá theo chuẩn "Bác Lợi".
    
    States:
    - ALIVE_VISIBLE: Giá đang hiển thị trên bảng điện bên Mua
    - ALIVE_HIDDEN: Giá đã biến mất khỏi Top 3 nhưng chưa chuyển sang Bán
    - DEAD: Giá đã xuất hiện bên Bán (session kết thúc)
    """
    def __init__(self, price, birth_row_idx, birth_side, birth_position, initial_vol):
        # Thông tin sinh
        self.price = price
        self.birth_row_idx = birth_row_idx      # Dòng sinh (theo index all_rows DESC)
        self.birth_side = birth_side            # 'mua' hoặc 'bán'
        self.birth_position = birth_position    # 1, 2, 3
        self.initial_vol = initial_vol
        
        # Trạng thái
        self.is_alive = True
        self.is_visible = True                  # False khi ẩn khỏi Top 3
        
        # Thông tin chết
        self.death_row_idx = None               # Dòng chết (khi chuyển sang Bán)
        self.death_side = None                  # 'bán' (luôn luôn)
        self.death_position = None              # 1, 2, 3
        
        # Tracking volume
        self.last_seen_vol = initial_vol        # Volume cuối cùng (để tính diff khi ẩn)
        self.last_seen_row_idx = birth_row_idx
        self.last_seen_position = birth_position
        
        # Lịch sử thay đổi
        self.changes = []                       # List các thay đổi volume
        self.row_indices = [birth_row_idx]      # Các dòng xuất hiện
        
    def update_visibility(self, row_idx, position, volume):
        """Cập nhật khi giá xuất hiện trên bảng"""
        self.is_visible = True
        self.last_seen_vol = volume
        self.last_seen_row_idx = row_idx
        self.last_seen_position = position
        if row_idx not in self.row_indices:
            self.row_indices.append(row_idx)
    
    def mark_hidden(self):
        """Đánh dấu giá đã ẩn (không còn trong Top 3)"""
        self.is_visible = False
        # Vẫn giữ is_alive = True
    
    def kill(self, death_row_idx, death_side, death_position):
        """Kết thúc vòng đời (giá chuyển sang Bán)"""
        self.is_alive = False
        self.is_visible = False
        self.death_row_idx = death_row_idx
        self.death_side = death_side
        self.death_position = death_position


def normalize_price(val):
    """Chuẩn hóa giá để so sánh"""
    if not val or val == "":
        return None
    try:
        val_str = str(val).replace(',', '.')
        f_val = float(val_str)
        return f"{f_val:.4f}".rstrip('0').rstrip('.')
    except:
        return str(val).strip()


def analyze_price_lifecycle_bacloi(all_rows):
    """
    Phân tích vòng đời giá theo chuẩn "Bác Lợi".
    
    LOGIC MỚI:
    1. Duyệt theo thời gian thực (Cũ → Mới): từ cuối list lên đầu (vì all_rows sort DESC)
    2. Với mỗi dòng:
       a. SCAN SELL SIDE TRƯỚC: Nếu giá X đang ALIVE bên Mua → KILL nó
       b. SCAN BUY SIDE: Nếu giá mới → CREATE, nếu giá cũ → UPDATE
    3. Hidden State: Giá không có trong dòng nhưng chưa DEAD → vẫn ALIVE
    
    Args:
        all_rows: List dữ liệu đã sort DESC theo thời gian
        
    Returns:
        Tuple: (sessions, price_tracker)
        - sessions: List các session theo format cũ (để tương thích)
        - price_tracker: Dict {normalized_price: PriceLifecycleState}
    """
    # Tracker: Key = normalized price, Value = PriceLifecycleState
    price_tracker = {}
    
    # Duyệt theo thời gian thực: Quá khứ → Hiện tại
    # all_rows[N-1] là cũ nhất, all_rows[0] là mới nhất
    N = len(all_rows)
    
    for chrono_idx in range(N - 1, -1, -1):  # N-1 → 0
        row = all_rows[chrono_idx]
        
        # =====================================================
        # PHASE 1: SCAN SELL SIDE - Tìm Death Triggers
        # =====================================================
        # Nếu giá X đang ALIVE bên Mua và xuất hiện bên Bán → KILL
        for pos in range(1, 4):
            sell_price_col = f"Giá chờ bán {pos}"
            sell_vol_col = f"Chờ bán {pos}"
            
            sell_price = row.get(sell_price_col, "")
            norm_sell_price = normalize_price(sell_price)
            
            if not norm_sell_price:
                continue
            
            # Kiểm tra xem giá này có đang ALIVE bên Mua không
            if norm_sell_price in price_tracker:
                state = price_tracker[norm_sell_price]
                if state.is_alive and state.birth_side == 'mua':
                    # DEATH TRIGGER: Giá đã chuyển từ Mua sang Bán
                    state.kill(
                        death_row_idx=chrono_idx,
                        death_side='bán',
                        death_position=pos
                    )
        
        # =====================================================
        # PHASE 2: SCAN BUY SIDE - Tìm Birth và Update
        # =====================================================
        for pos in range(1, 4):
            buy_price_col = f"Giá chờ mua {pos}"
            buy_vol_col = f"Chờ mua {pos}"
            buy_change_col = f"Tăng/giảm chờ mua {pos}"
            
            buy_price = row.get(buy_price_col, "")
            norm_buy_price = normalize_price(buy_price)
            
            if not norm_buy_price:
                continue
            
            buy_vol = convert_to_int(row.get(buy_vol_col, 0))
            
            if norm_buy_price not in price_tracker:
                # BIRTH: Giá xuất hiện lần đầu bên Mua
                state = PriceLifecycleState(
                    price=norm_buy_price,
                    birth_row_idx=chrono_idx,
                    birth_side='mua',
                    birth_position=pos,
                    initial_vol=buy_vol
                )
                price_tracker[norm_buy_price] = state
            else:
                # UPDATE: Giá đã tồn tại
                state = price_tracker[norm_buy_price]
                
                if state.is_alive and state.birth_side == 'mua':
                    # Tính diff nếu giá đang visible hoặc vừa xuất hiện lại từ hidden
                    old_vol = state.last_seen_vol
                    diff = buy_vol - old_vol
                    
                    # Lưu change nếu có thay đổi
                    if diff != 0:
                        state.changes.append({
                            'row_idx': chrono_idx,
                            'diff': diff,
                            'position': pos
                        })
                    
                    # Update state
                    state.update_visibility(chrono_idx, pos, buy_vol)
        
        # =====================================================
        # PHASE 3: SCAN SELL SIDE - Cũng track session bên Bán
        # =====================================================
        for pos in range(1, 4):
            sell_price_col = f"Giá chờ bán {pos}"
            sell_vol_col = f"Chờ bán {pos}"
            
            sell_price = row.get(sell_price_col, "")
            norm_sell_price = normalize_price(sell_price)
            
            if not norm_sell_price:
                continue
            
            sell_vol = convert_to_int(row.get(sell_vol_col, 0))
            
            # Nếu giá này chưa có trong tracker (sinh bên Bán)
            if norm_sell_price not in price_tracker:
                state = PriceLifecycleState(
                    price=norm_sell_price,
                    birth_row_idx=chrono_idx,
                    birth_side='bán',
                    birth_position=pos,
                    initial_vol=sell_vol
                )
                price_tracker[norm_sell_price] = state
            else:
                state = price_tracker[norm_sell_price]
                # Nếu sinh bên Bán và vẫn alive bên Bán → update
                if state.is_alive and state.birth_side == 'bán':
                    old_vol = state.last_seen_vol
                    diff = sell_vol - old_vol
                    if diff != 0:
                        state.changes.append({
                            'row_idx': chrono_idx,
                            'diff': diff,
                            'position': pos
                        })
                    state.update_visibility(chrono_idx, pos, sell_vol)
    
    # =====================================================
    # PHASE 4: Convert sang format sessions cũ (backward compatible)
    # =====================================================
    sessions = []
    
    for norm_price, state in price_tracker.items():
        # Chỉ tạo session cho các giá đã DEAD (có death marker)
        # Hoặc các giá đang ALIVE (để tô màu)
        
        if state.birth_side == 'mua':
            # Session bên Mua
            session = {
                'price': state.price,
                'side': 'mua',
                'position': state.birth_position,
                'start_idx': min(state.row_indices) if state.row_indices else state.birth_row_idx,
                'end_idx': max(state.row_indices) if state.row_indices else state.birth_row_idx,
                'changes': [c['diff'] for c in state.changes],
                'is_alive': state.is_alive,
                'is_dead': not state.is_alive,
                'death_row_idx': state.death_row_idx,
                'death_side': state.death_side,
                'death_position': state.death_position,
                '_state': state  # Reference to full state object
            }
            sessions.append(session)
        
        if state.birth_side == 'bán':
            # Session bên Bán
            session = {
                'price': state.price,
                'side': 'bán',
                'position': state.birth_position,
                'start_idx': min(state.row_indices) if state.row_indices else state.birth_row_idx,
                'end_idx': max(state.row_indices) if state.row_indices else state.birth_row_idx,
                'changes': [c['diff'] for c in state.changes],
                'is_alive': state.is_alive,
                'is_dead': not state.is_alive,
                'death_row_idx': None,
                'death_side': None,
                'death_position': None,
                '_state': state
            }
            sessions.append(session)
    
    return sessions, price_tracker


def analyze_price_lifecycle(all_rows):
    """
    Wrapper function để giữ backward compatibility.
    Gọi analyze_price_lifecycle_bacloi() và trả về sessions.
    """
    sessions, _ = analyze_price_lifecycle_bacloi(all_rows)
    return sessions


# ========================================
# 1. CẬP NHẬT HÀM GHI TỔNG HỢP (BÁC LỢI LOGIC V2)
# ========================================
def write_summary_to_rows(all_rows, sessions, matched_totals_global=None, lifecycle_map=None):
    """
    Ghi các giá trị tổng hợp vào all_rows dựa trên price sessions.
    
    BÁC LỢI LOGIC V2:
    - CHỈ ghi summary cho sessions đã DEAD (có death_row_idx)
    - Vị trí ghi: Tại death_row_idx (điểm kết thúc - khi giá chuyển sang Bán)
    - Summary được ghi vào cột "Tổng tăng giảm chờ bán" (vì death xảy ra bên Bán)
    """
    for session in sessions:
        # BÁC LỢI: Chỉ xử lý sessions đã DEAD (có death marker)
        is_dead = session.get('is_dead', False)
        death_row_idx = session.get('death_row_idx')
        death_position = session.get('death_position')
        
        if not is_dead or death_row_idx is None:
            continue
        
        # Session đã DEAD - tính tổng hợp
        changes = session.get('changes', [])
        neg_sum = sum(c for c in changes if c < 0)
        pos_sum = sum(c for c in changes if c > 0)
        
        # Lấy state object để tính Net chính xác
        state = session.get('_state')
        if state:
            # Net = Initial Vol (lúc sinh) - Final Vol (lúc chết, = 0 vì đã bị quét)
            net_result = neg_sum + pos_sum + (0 - state.initial_vol)
        else:
            net_result = neg_sum + pos_sum
        
        # Ghi vào cột Tổng tăng giảm - BÊN BÁN (vì death xảy ra bên Bán)
        total_col = f"Tổng tăng giảm chờ bán {death_position}"
        
        # Ghi từ death_row_idx (vị trí marker xanh - END_OF_LIFE)
        # Dòng 1: Tổng Giảm (tại death_row_idx)
        if death_row_idx < len(all_rows):
            all_rows[death_row_idx][total_col] = neg_sum
        
        # Dòng 2: Tổng Tăng (death_row_idx + 1)
        if death_row_idx + 1 < len(all_rows):
            all_rows[death_row_idx + 1][total_col] = pos_sum
        
        # Dòng 3: Net (death_row_idx + 2)
        if death_row_idx + 2 < len(all_rows):
            all_rows[death_row_idx + 2][total_col] = net_result

    return all_rows

def inject_matched_totals(all_rows, matched_totals_global, lifecycle_map, price_sessions):
    """
    Ghi dữ liệu Matched Pairs (Total Neg/Pos) vào các dòng all_rows.
    
    BÁC LỢI LOGIC V2:
    - Chỉ inject cho sessions đã DEAD
    - Vị trí: Dòng 4, 5 sau death_row_idx (tức death_row_idx + 3, death_row_idx + 4)
    - Cột: Tổng tăng giảm chờ bán (vì death xảy ra bên Bán)
    """
    if not matched_totals_global:
        return all_rows
    
    def normalize_price_val(val):
        if not val or val == "": return None
        try:
            return f"{float(str(val).replace(',', '.')):.4f}".rstrip('0').rstrip('.')
        except: return str(val).strip()

    for session in price_sessions:
        is_dead = session.get('is_dead', False)
        death_row_idx = session.get('death_row_idx')
        death_position = session.get('death_position')
        price = session.get('price')
        
        if not is_dead or death_row_idx is None:
            continue
        
        norm_price = normalize_price_val(price)
        if not norm_price or norm_price not in matched_totals_global:
            continue
        
        matched_info = matched_totals_global[norm_price]
        total_col = f"Tổng tăng giảm chờ bán {death_position}"
        
        # Ghi matched totals vào dòng 4, 5 (sau summary rows 1,2,3)
        target_idx_neg = death_row_idx + 3
        target_idx_pos = death_row_idx + 4
        
        if target_idx_neg < len(all_rows):
            all_rows[target_idx_neg][total_col] = matched_info['neg']
        if target_idx_pos < len(all_rows):
            all_rows[target_idx_pos][total_col] = matched_info['pos']
            
    return all_rows

def detect_matched_pairs(all_rows, lifecycle_map):
    """
    Phân tích và bắt cặp các lệnh Tăng trước - Giảm sau (FIFO).
    
    CRITICAL UPDATE 2.0:
    1. Scope: CHỈ tính cho phần lifecycle ĐÃ KẾT THÚC (có END_OF_LIFE marker).
    2. Sort: Duyệt theo trình tự THỜI GIAN THỰC (Quá khứ -> Hiện tại) để đảm bảo "Tăng trước".
    3. Matching: Dùng Queue để đảm bảo FIFO.
    
    Returns: (matched_indices_set, matched_totals_by_price)
    """
    def normalize_price(val):
        if not val or val == "": return None
        try:
            return f"{float(str(val).replace(',', '.')):.4f}".rstrip('0').rstrip('.')
        except: return str(val).strip()

    # Bước 1: Pre-calculate prices with START_OF_LIFE markers to avoid O(N^2) search
    # Key: Price -> Boolean (True if price has START_OF_LIFE marker)
    prices_with_start_marker = set()
    for (r_idx, col), status in lifecycle_map.items():
        if status == 'START_OF_LIFE':
            # Identify which price column this corresponds to
            # col is like "Chờ mua 1"
            parts = col.split()
            if len(parts) >= 3:
                side = 'mua' if 'mua' in parts[1].lower() else 'bán'
                pos = parts[2]
                price_col = f"Giá chờ {side} {pos}"
                p_val = all_rows[r_idx].get(price_col)
                norm_p = normalize_price(p_val)
                if norm_p:
                    prices_with_start_marker.add(norm_p)

    # Bước 2: Gom nhóm lịch sử biến động theo giá
    # Key: Price -> Value: List of entries (đã sort theo thời gian tăng dần)
    price_histories = {} 
    
    # all_rows đang xếp từ Mới -> Cũ (0 là mới nhất)
    # Ta duyệt NGƯỢC từ cuối lên đầu (N -> 0) để có thứ tự: Quá khứ -> Hiện tại
    N = len(all_rows)
    for i in range(N - 1, -1, -1):
        row = all_rows[i]
        for side in ['mua', 'bán']:
            for pos in range(1, 4):
                p_col = f"Giá chờ {side} {pos}"
                read_c_col = f"Tăng/giảm chờ {side} {pos}" # Key để ĐỌC dữ liệu từ ROW
                target_c_col = f"Tăng/giảm Chờ {side} {pos}" # Key để LƯU vào MATCHED INDICES (để khớp với Coloring)
                
                price = normalize_price(row.get(p_col))
                
                # Check 1: Giá trị thay đổi phải != 0
                try:
                    change = float(row.get(read_c_col, 0))
                except:
                    change = 0
                    
                if not price or change == 0:
                    continue
                
                # Check 2: Scope - Chỉ xử lý nếu giá này thuộc lifecycle đã kết thúc
                if price in prices_with_start_marker:
                    if price not in price_histories:
                        price_histories[price] = []
                    
                    price_histories[price].append({
                        'row_idx': i,
                        'col_name': target_c_col,     # LƯU 'Tăng/giảm Chờ...' (Title Case) để khớp Coloring
                        'value': change,
                        'time': row.get('Thời gian chi tiết') # Debug info
                    })

    matched_indices = set()
    matched_totals = {} # price -> {'pos': 0, 'neg': 0}

    # Bước 3: Thực hiện Matching (FIFO Queue)
    for price, history in price_histories.items():
        pending_increases = [] 
        
        if price not in matched_totals:
            matched_totals[price] = {'pos': 0, 'neg': 0}

        for entry in history:
            val = entry['value']
            
            if val > 0:
                pending_increases.append(entry)
            elif val < 0:
                target_abs = abs(val)
                match_found = False
                
                for idx, inc_entry in enumerate(pending_increases):
                    if abs(inc_entry['value'] - target_abs) < 0.001:
                        match_found = True
                        matched_indices.add((inc_entry['row_idx'], inc_entry['col_name']))
                        matched_indices.add((entry['row_idx'], entry['col_name']))
                        matched_totals[price]['pos'] += inc_entry['value']
                        matched_totals[price]['neg'] += val
                        pending_increases.pop(idx)
                        break

                
                if not match_found:
                    # Lệnh giảm này không tìm được đối ứng -> Bỏ qua
                    pass
        
    return matched_indices, matched_totals



# ========================================
# MAIN EXPORT FUNCTION
# ========================================
def export_to_excel(json_file, output_folder):
    try:
        with open(json_file, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except Exception as e:
        print(f"❌ Lỗi khi đọc file JSON {json_file}: {e}")
        raise
    
    color_tracker = PriceColorTracker()
    
    timestamps = sorted(data.keys())
    all_rows = []
    
    # Parse JSON
    for timestamp in timestamps:
        entry = data[timestamp]
        zone = entry.get('zone', [{} for _ in range(3)])
        
        try:
            dt_obj = datetime.strptime(timestamp, "%H:%M:%S.%f")
        except ValueError:
            dt_obj = datetime.strptime(timestamp, "%H:%M:%S")
        timestamp_formatted = dt_obj.strftime("%H:%M:%S")

        row = {
            'Thời gian chi tiết': timestamp,
            'Thời gian': timestamp_formatted,
            'Giá': entry.get('Giá', {}).get('Lần 1', '') or '0',
            'Khối lượng': entry.get('KL', {}).get('Lần 1', '') or '0',
            'Loại': entry.get('M/B', {}).get('Lần 1', '') or '',
            'Khớp lần 1': entry.get('Khớp', {}).get('Lần 1', '') or ''
        }
        
        for i in range(3):
            zone_data = zone[i] if i < len(zone) else {}
            row[f'Chờ mua {i+1}'] = convert_to_int(zone_data.get(f'KL_mua {i+1}', '0'))
            row[f'Giá chờ mua {i+1}'] = zone_data.get(f'Gia_mua {i+1}', '') or ''
            row[f'Chờ bán {i+1}'] = convert_to_int(zone_data.get(f'KL_ban {i+1}', '0'))
            row[f'Giá chờ bán {i+1}'] = zone_data.get(f'Gia_ban {i+1}', '') or ''
        
        all_rows.append(row)

    # Filter duplicates
    last_change = None
    for i in range(len(all_rows)):
        curr_row = all_rows[i]
        if i == 0:
            last_change = {
                'Giá': curr_row['Giá'],
                'Khối lượng': curr_row['Khối lượng'],
                'Loại': curr_row['Loại']
            }
        else:
            if (curr_row['Giá'] == last_change['Giá'] and
                curr_row['Khối lượng'] == last_change['Khối lượng'] and
                curr_row['Loại'] == last_change['Loại']):
                curr_row['Giá'] = ''
                curr_row['Khối lượng'] = ''
                curr_row['Loại'] = ''
            else:
                last_change = {
                    'Giá': curr_row['Giá'],
                    'Khối lượng': curr_row['Khối lượng'],
                    'Loại': curr_row['Loại']
                }

    # Mark price changes
    all_rows = mark_price_change(all_rows)
    
    # Calculate differences
    for i in range(len(all_rows)):
        for side in ['mua', 'bán']:
            diffs = calculate_diff_for_side(all_rows, i, side)
            for j in range(3):
                all_rows[i][f"Tăng/giảm chờ {side} {j+1}"] = diffs[j]
        
        # Bán quét logic
        row = all_rows[i]
        if detect_ban_quet_by_delta(all_rows, i):
            row["Bán quét"] = "1"
        else:
            row["Bán quét"] = ""

    # Sweep detection rows
    new_rows = []
    for i, row in enumerate(all_rows):
        if i == len(all_rows) - 1 or i == 0:
            continue
        next_row = all_rows[i + 1]
        if next_row.get("Bán quét") == "1":
            new_row = row.copy()
            sell_vol = convert_to_int(next_row.get("Chờ mua 1"))
            sell_price = to_float(next_row.get("Giá chờ mua 1"))
            is_stop = True
            
            for j in range(1, 4):
                prev_price = to_float(row.get(f"Giá chờ mua {j}"))
                prev_vol = convert_to_int(row.get(f"Chờ mua {j}"))
                if prev_price == sell_price and is_stop:
                    new_row[f"Tăng/giảm chờ mua {j}"] = sell_vol - prev_vol
                    is_stop = False
                elif prev_price != sell_price and not is_stop:
                    new_row[f"Tăng/giảm chờ mua {j}"] = 0
                else:
                    new_row[f"Tăng/giảm chờ mua {j}"] = 0 - prev_vol
                    next_row["Tăng/giảm chờ mua 1"] = ""
            
            if is_stop:
                next_row["Tăng/giảm chờ mua 1"] = ""
                next_row["Tăng/giảm chờ mua 2"] = ""
                next_row["Tăng/giảm chờ mua 3"] = ""
                
            new_row["Thời gian"] = row["Thời gian"]
            new_row["Giá"] = ""
            new_row["Khối lượng"] = ""
            new_row["Loại"] = ""
            new_row["Bán quét"] = "2"
            new_rows.append(new_row)
        new_rows.append(row)
    
    all_rows = new_rows
    
    # Sort thời gian giảm dần (mới nhất lên trên)
    all_rows = sorted(all_rows, key=lambda x: x.get('Thời gian chi tiết', ''), reverse=True)
    
    # Analyze price lifecycle using BÁC LỢI algorithm
    price_sessions, price_tracker = analyze_price_lifecycle_bacloi(all_rows)
    
    # First pass: write summary (without matched totals yet)
    all_rows = write_summary_to_rows(all_rows, price_sessions, None, None)

    # ========================================
    # BUILD LIFECYCLE MAP - BÁC LỢI LOGIC (UPDATED)
    # ========================================
    # START_OF_LIFE: Lần đầu giá xuất hiện bên CHỜ MUA (birth_row_idx)
    # END_OF_LIFE: Lần cuối cùng giá xuất hiện bên CHỜ MUA trước khi chết (last_seen_row_idx)
    # ========================================
    
    lifecycle_map = {}
    
    for norm_price, state in price_tracker.items():
        if state.birth_side == 'mua':
            # START marker: Điểm sinh (vị trí cũ nhất trong all_rows DESC)
            birth_vol_col = f"Chờ mua {state.birth_position}"
            lifecycle_map[(state.birth_row_idx, birth_vol_col)] = 'START_OF_LIFE'
            
            # END marker: Chỉ đánh dấu nếu session đã DEAD (chuyển sang Bán)
            # FIX: Đánh dấu vào vị trí last_seen_row_idx (lần cuối nhìn thấy bên Mua)
            if not state.is_alive and state.death_row_idx is not None:
                # Lấy vị trí và cột của lần cuối cùng xuất hiện bên Mua
                last_seen_row = state.last_seen_row_idx
                last_seen_pos = state.last_seen_position
                last_seen_vol_col = f"Chờ mua {last_seen_pos}"
                
                # Chỉ đánh dấu nếu khác vị trí sinh (để tránh đè màu)
                if last_seen_row != state.birth_row_idx:
                     lifecycle_map[(last_seen_row, last_seen_vol_col)] = 'END_OF_LIFE'
                else:
                    # Nếu sinh và tử cùng 1 dòng (hiếm), ưu tiên màu END? 
                    # Hoặc giữ START? User yêu cầu START là khi xuất hiện lần đầu.
                    # Logic hiện tại: START ưu tiên hơn nếu trùng nhau, nhưng END quan trọng để biết chết.
                    # Quyết định: Nếu trùng, coi như vừa sinh đã bị định tử -> END
                    lifecycle_map[(last_seen_row, last_seen_vol_col)] = 'END_OF_LIFE'
        
        elif state.birth_side == 'bán':
             # Session sinh bên Bán - chỉ đánh dấu START (như cũ, hoặc user không care)
             # Tạm thời giữ nguyên logic tracking
             pass

    # NOW detect matched pairs with lifecycle info
    matched_indices_set, matched_totals_global = detect_matched_pairs(all_rows, lifecycle_map)
    
    # Second pass: write summary WITH matched totals
    # IMPORTANT: Pass lifecycle_map to ensure we only write to END_OF_LIFE sessions
    all_rows = write_summary_to_rows(all_rows, price_sessions, matched_totals_global, lifecycle_map)
    
    # Third pass: Inject matched totals independent of session logic
    all_rows = inject_matched_totals(all_rows, matched_totals_global, lifecycle_map, price_sessions)


    # Create Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Dữ liệu"

    # VIETNAMESE column names
    headers = [
        "Thời gian", "Giá", "Khối lượng", "Loại",
        "Tăng/giảm chờ mua 1", "Tăng/giảm chờ bán 1",
        "Tăng/giảm chờ mua 2", "Tăng/giảm chờ bán 2",
        "Tăng/giảm chờ mua 3", "Tăng/giảm chờ bán 3",
        "Loại chờ mua mức 1 (C1)", "Loại chờ bán mức 1 (D1)",
        "Loại chờ mua mức 2 (C2)", "Loại chờ bán mức 2 (D2)",
        "Loại chờ mua mức 3 (C3)", "Loại chờ bán mức 3 (D3)",
        "Chờ mua 1", "Chờ bán 1", "Chờ mua 2", "Chờ bán 2",
        "Chờ mua 3", "Chờ bán 3", " ",
        "Giá chờ mua 1", "Giá chờ bán 1",
        "Giá chờ mua 2", "Giá chờ bán 2",
        "Giá chờ mua 3", "Giá chờ bán 3",
        "Thay đổi bước giá", "Bán quét",
        # VIETNAMESE Total Change columns
        "Tổng tăng giảm chờ mua 1", "Tổng tăng giảm chờ bán 1",
        "Tổng tăng giảm chờ mua 2", "Tổng tăng giảm chờ bán 2",
        "Tổng tăng giảm chờ mua 3", "Tổng tăng giảm chờ bán 3",
    ]
    ws.append(headers)

    # Write data rows (simple - all data already in all_rows)
    for row in all_rows:
        ws.append([row.get(header, '') for header in headers])

    # APPLY COLORING
    color_increase = PatternFill(start_color="BAFFC9", end_color="BAFFC9", fill_type="solid") # Xanh nhạt
    color_decrease = PatternFill(start_color="FFFFBA", end_color="FFFFBA", fill_type="solid") # Vàng nhạt
    dark_red_fill = PatternFill(start_color="F08080", end_color="F08080", fill_type="solid")
    light_gray_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    matched_fill_neg = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid") # Xanh dương đậm
    matched_fill_pos = PatternFill(start_color="BF8F00", end_color="BF8F00", fill_type="solid") # Vàng đậm
    white_font = openpyxl.styles.Font(color="FFFFFF") # Font trắng cho nền đậm
    
    # Row-level coloring
    excel_row_idx = 2
    for data_row_idx, row in enumerate(all_rows):
        # 1. Tô màu dòng Thay đổi bước giá & Bán quét
        if row.get("Thay đổi bước giá") == 1:
            direction = row.get("price_direction", "decrease")
            fill_color = color_decrease if direction == "decrease" else color_increase
            for c_idx in range(1, len(headers) + 1):
                ws.cell(row=excel_row_idx, column=c_idx).fill = fill_color
        
        if row.get("Bán quét") == "2":
            for col_idx in range(1, len(headers) + 1):
                ws.cell(row=excel_row_idx, column=col_idx).fill = dark_red_fill
        
        if "Loại" in headers and row.get("Loại") == "B":
            type_col_idx = headers.index("Loại") + 1
            ws.cell(row=excel_row_idx, column=type_col_idx).fill = light_gray_fill
        
        # 2. Tô màu Pastel theo Giá cho các cột liên quan (Giá, Vol, Diff, TOTAL)
        price_columns = {
            "Giá chờ mua 1": {
                "price_col_idx": headers.index("Giá chờ mua 1") + 1,
                "vol_col_idx": headers.index("Chờ mua 1") + 1,
                "vol_col_name": "Chờ mua 1",
                "var_col_idx": headers.index("Tăng/giảm chờ mua 1") + 1,
                "total_col_idx": headers.index("Tổng tăng giảm chờ mua 1") + 1,
            },
            "Giá chờ bán 1": {
                "price_col_idx": headers.index("Giá chờ bán 1") + 1,
                "vol_col_idx": headers.index("Chờ bán 1") + 1,
                "vol_col_name": "Chờ bán 1",
                "var_col_idx": headers.index("Tăng/giảm chờ bán 1") + 1,
                "total_col_idx": headers.index("Tổng tăng giảm chờ bán 1") + 1,
            },
            "Giá chờ mua 2": {
                "price_col_idx": headers.index("Giá chờ mua 2") + 1,
                "vol_col_idx": headers.index("Chờ mua 2") + 1,
                "vol_col_name": "Chờ mua 2",
                "var_col_idx": headers.index("Tăng/giảm chờ mua 2") + 1,
                "total_col_idx": headers.index("Tổng tăng giảm chờ mua 2") + 1,
            },
            "Giá chờ bán 2": {
                "price_col_idx": headers.index("Giá chờ bán 2") + 1,
                "vol_col_idx": headers.index("Chờ bán 2") + 1,
                "vol_col_name": "Chờ bán 2",
                "var_col_idx": headers.index("Tăng/giảm chờ bán 2") + 1,
                "total_col_idx": headers.index("Tổng tăng giảm chờ bán 2") + 1,
            },
            "Giá chờ mua 3": {
                "price_col_idx": headers.index("Giá chờ mua 3") + 1,
                "vol_col_idx": headers.index("Chờ mua 3") + 1,
                "vol_col_name": "Chờ mua 3",
                "var_col_idx": headers.index("Tăng/giảm chờ mua 3") + 1,
                "total_col_idx": headers.index("Tổng tăng giảm chờ mua 3") + 1,
            },
            "Giá chờ bán 3": {
                "price_col_idx": headers.index("Giá chờ bán 3") + 1,
                "vol_col_idx": headers.index("Chờ bán 3") + 1,
                "vol_col_name": "Chờ bán 3",
                "var_col_idx": headers.index("Tăng/giảm chờ bán 3") + 1,
                "total_col_idx": headers.index("Tổng tăng giảm chờ bán 3") + 1,
            },
        }

        for price_header, col_info in price_columns.items():
            price_value = row.get(price_header, "")
            
            if price_value and price_value != "":
                color_hex = color_tracker.get_color_for_price(price_value)
                
                if color_hex:
                    # 1. Màu chuẩn (Base)
                    base_fill = PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")
                    
                    # Tô màu mặc định cho: Giá, Biến động
                    ws.cell(row=excel_row_idx, column=col_info["price_col_idx"]).fill = base_fill
                    ws.cell(row=excel_row_idx, column=col_info["var_col_idx"]).fill = base_fill
                    
                    # Tô màu Tổng Hợp (Full Column)
                    if "total_col_idx" in col_info:
                         ws.cell(row=excel_row_idx, column=col_info["total_col_idx"]).fill = base_fill
                    
                    # 2. Xử lý Highlight cho cột VOLUME (Lifecycle)
                    vol_fill_base = base_fill # Mặc định là chuẩn
                    vol_col_name = col_info.get("vol_col_name")
                    
                    if vol_col_name:
                         # Check lifecycle map
                         lifecycle_status = lifecycle_map.get((data_row_idx, vol_col_name))
                         if lifecycle_status == 'END_OF_LIFE':
                             vol_fill_base = PatternFill(start_color="31869B", end_color="31869B", fill_type="solid")
                         elif lifecycle_status == 'START_OF_LIFE':
                             vol_fill_base = PatternFill(start_color="76933C", end_color="76933C", fill_type="solid")
                    
                    ws.cell(row=excel_row_idx, column=col_info["vol_col_idx"]).fill = vol_fill_base

                    # 3. Xử lý Highlight cho cột TĂNG/GIẢM (Matched Pairs)
                    var_col_name = f"Tăng/giảm {vol_col_name}"
                    if (data_row_idx, var_col_name) in matched_indices_set:
                        # Lấy giá trị ô để biết tô âm hay dương
                        var_cell = ws.cell(row=excel_row_idx, column=col_info["var_col_idx"])
                        val = var_cell.value
                        try:
                            f_val = float(val) if val else 0
                        except:
                            f_val = 0
                        
                        if f_val < 0:
                            var_cell.fill = matched_fill_neg
                        else:
                            var_cell.fill = matched_fill_pos
                        var_cell.font = white_font
        
        excel_row_idx += 1

    # Save
    stock_name = os.path.basename(json_file).split('.')[0]
    excel_file = os.path.join(output_folder, f"{stock_name}.xlsx")
    wb.save(excel_file)
    print(f"   [DONE] Exported to Excel: {excel_file}")


# ========================================
# BATCH PROCESSING
# ========================================
def process_folder():
    print("=" * 60)
    print("📊 JSON to Excel Converter - Advanced Mode")
    print("=" * 60)
    
    input_folder = input("\n📁 Nhập đường dẫn thư mục chứa file JSON: ").strip()
    
    if not os.path.exists(input_folder):
        print(f"❌ Lỗi: Thư mục không tồn tại: {input_folder}")
        return
    
    if not os.path.isdir(input_folder):
        print(f"❌ Lỗi: Đường dẫn không phải là thư mục: {input_folder}")
        return
    
    json_files = [f for f in os.listdir(input_folder) if f.endswith('.json')]
    
    if not json_files:
        print(f"❌ Không tìm thấy file JSON nào trong thư mục: {input_folder}")
        return
    
    print(f"\n✅ Tìm thấy {len(json_files)} file JSON:")
    for idx, f in enumerate(json_files, 1):
        print(f"   {idx}. {f}")
    
    input_folder_name = os.path.basename(input_folder.rstrip(os.sep))
    parent_dir = os.path.dirname(input_folder.rstrip(os.sep))
    output_folder = os.path.join(parent_dir, f"{input_folder_name}_excel")
    
    os.makedirs(output_folder, exist_ok=True)
    print(f"\n📂 Thư mục xuất: {output_folder}")
    
    print(f"\n🚀 Bắt đầu xử lý...\n")
    success_count = 0
    failed_files = []
    
    for idx, json_filename in enumerate(json_files, 1):
        json_path = os.path.join(input_folder, json_filename)
        print(f"[{idx}/{len(json_files)}] Đang xử lý: {json_filename}...", end=" ")
        
        try:
            export_to_excel(json_path, output_folder)
            success_count += 1
        except Exception as e:
            print(f"❌ Lỗi: {e}")
            failed_files.append(json_filename)
    
    print("\n" + "=" * 60)
    print("📋 KẾT QUẢ XỬ LÝ")
    print("=" * 60)
    print(f"✅ Thành công: {success_count} file")
    print(f"❌ Thất bại:   {len(failed_files)} file")
    
    if failed_files:
        print("\n🔴 Danh sách file thất bại:")
        for failed_file in failed_files:
            print(f"   - {failed_file}")
    
    print(f"\n📂 Thư mục xuất: {output_folder}")
    print("=" * 60)
    print("\n✨ Hoàn tất!")


if __name__ == "__main__":
    process_folder()