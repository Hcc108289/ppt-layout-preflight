"""Create two original PDF examples without embedding font files or external assets."""
from pathlib import Path

def make(path, moved):
    parts = [b'', b'', b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
    pages = []
    for i, title in enumerate(("Field Notes: Night Route", "Timetable", "Route Overview", "Checklist"), 1):
        pages.append(len(parts)+1)
        parts.append(f'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 720 405] /Resources << /Font << /F1 3 0 R >> >> /Contents {len(parts)+2} 0 R >>'.encode('ascii'))
        x,y=(160,234) if moved and i==1 else (54,280)
        stream=(f'.96 .95 .91 rg 0 0 720 405 re f .14 .32 .35 rg 0 365 720 40 re f '
                f'.91 .94 .67 rg BT /F1 14 Tf 54 380 Td (NIGHT ROUTE     /     {i:02}) Tj ET '
                f'.09 .18 .20 rg BT /F1 33 Tf {x} {y} Td ({title}) Tj ET '
                f'BT /F1 20 Tf 54 202 Td (Campus shuttle pilot) Tj ET '
                f'BT /F1 14 Tf 54 162 Td (Library West Gate / Student Center / North Hall) Tj ET '
                f'.27 .43 .44 rg 54 129 612 1 re f BT /F1 12 Tf 54 76 Td (Synthetic comparison sample) Tj ET '
                f'BT /F1 12 Tf 632 76 Td ({i}/4) Tj ET ').encode('ascii')
        parts.append(b'<< /Length '+str(len(stream)).encode()+b' >>\nstream\n'+stream+b'\nendstream')
    parts[0]=b'<< /Type /Catalog /Pages 2 0 R >>'
    parts[1]=('<< /Type /Pages /Count 4 /Kids ['+' '.join(f'{n} 0 R' for n in pages)+'] >>').encode()
    pdf=b'%PDF-1.4\n'
    offsets=[]
    for j, obj in enumerate(parts,1):
        offsets.append(len(pdf))
        pdf+=f'{j} 0 obj\n'.encode()+obj+b'\nendobj\n'
    idx=len(pdf)
    pdf+=f'xref\n0 {len(parts)+1}\n0000000000 65535 f \n'.encode()
    pdf+=b''.join(f'{p:010} 00000 n \n'.encode() for p in offsets)
    pdf+=f'trailer\n<< /Size {len(parts)+1} /Root 1 0 R >>\nstartxref\n{idx}\n%%EOF\n'.encode()
    path.write_bytes(pdf)

if __name__ == '__main__':
    here=Path(__file__).resolve().parent
    make(here/'baseline.pdf',False)
    make(here/'shifted.pdf',True)
