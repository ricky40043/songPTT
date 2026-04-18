import sys
import os
import re

# Add current directory to path
sys.path.append(os.getcwd())

from app import parse_songs

def test_long_formula_parsing():
    content = """堅強的愛
(A)
無論或死或生或天使|執政掌權現在或將來～～～
或高處低處任何受造物|都不能將我與祢愛隔絕
(B)
Oh oh oh Oh oh oh
(C)
主祢的愛情 刻在我心版上|眾水不能熄滅 海不能淹沒
主祢的愛情 堅強勝過死亡|都不能將我與祢愛隔絕
(D)
我知道故事結局|我終將從曠野出來
是靠著我心所愛
(E)
祢愛最高 祢愛最寬廣|祢愛最深 祢愛無止盡
(F)
堅強的愛 堅強的愛｜主因祢 堅強的愛 堅強的愛
==============================
四個八拍(15s) + A*2 （女生）+ B*4 + C + B*4 + D*4 + E*4 + A*2 + B*4 + D*4 + E*4 + A*2 + F*4 + B*4

好土
(A)
我渴望成為好土 讓你話語進入
我渴望成為好土 結出三十 六十 一百倍的果實
(B)
我要與你 同釘十架|雖選擇死去　反找到生命
==============================
D*3 + A*2 + B*2 + C*3 + D*3 + E*8+ F*3 + G*2 + H*2 + D*3 + D*3 (高聲) + 間奏八個八拍: 現在為自己能獻上，來榮耀神，一起開口禱告 + I*2 + 一個八拍 + J*2
"""
    
    songs = parse_songs(content)
    print(f"Total songs parsed: {len(songs)}")
    
    for i, s in enumerate(songs):
        print(f"Song {i+1}: {s['title']}")
        print(f"  Order: {s['order_line']}")
        # Error check
        if not s['order_line']:
            print(f"  ERROR: Song {i+1} has NO ORDER LINE!")
        else:
            print(f"  SUCCESS: Song {i+1} found order line.")

if __name__ == "__main__":
    test_long_formula_parsing()
