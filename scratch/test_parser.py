import sys
import os

# Add current directory to path so we can import app
sys.path.append(os.getcwd())

from app import expand_formula

def test_expansion():
    sections = {
        'A': ['A line 1', 'A line 2'],
        'B': ['B line 1'],
        'C': ['C line 1'],
        'D': ['D line 1'],
        'E': ['E line 1'],
        'F': ['F line 1']
    }
    
    # Formula from user screenshot: Ax3+四個八拍+Bx5+C+D+E+尾奏+Fx4
    # Note: User had spaces in screenshot, but typed Ax3 without space
    formula = "Ax3 + 四個八拍 + Bx5 + C + D + E + 尾奏 + Fx4"
    
    print(f"Testing formula: {formula}")
    slides = expand_formula(sections, formula)
    
    print(f"Total slides generated: {len(slides)}")
    
    # Validation
    # A has 2 lines -> 2 slides per A. Ax3 -> 6 slides.
    # Four 8 beats -> 1 blank slide. (Total 7)
    # B has 1 line -> 1 slide per B. Bx5 -> 5 slides. (Total 12)
    # C, D, E -> 3 slides. (Total 15)
    # Ending -> 1 blank slide. (Total 16)
    # F has 1 line -> 4 slides. (Total 20)
    
    for i, s in enumerate(slides):
        label = s.get('label', 'BLANK')
        content = s['lines'][0] if s['lines'] else 'BLANK'
        print(f"Slide {i+1}: {label} - {content}")

    assert len(slides) == 20
    print("SUCCESS: Formula parsed correctly!")

if __name__ == "__main__":
    test_expansion()
