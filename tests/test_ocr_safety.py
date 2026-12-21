import os
import sys,os,time,glob
sys.path.insert(0,''+os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','app')+'')
def check(c,m): print('PASS' if c else 'FAIL',m)
if __name__=="__main__":
    import ocrworker, reader
    from PIL import Image, ImageDraw
    im=Image.new('RGB',(800,200),'white'); ImageDraw.draw=ImageDraw.Draw(im); ImageDraw.Draw(im).text((20,80),"Balance Sheet total 12345",fill='black')
    w=ocrworker.get(); t=time.time(); r=reader._ocr(im); check(isinstance(r,list),f'OCR in helper process ({time.time()-t:.1f}s)')
    w.p.kill(); time.sleep(1)
    r=reader._ocr(im); check(isinstance(r,list),'helper killed, next page restarts it automatically')
    big=Image.new('RGB',(9000,9000),'white'); r=reader._ocr(big); check(isinstance(r,list),'huge picture is shrunk, no crash')
    ocrworker.get().timeout=0.01; 
    try: reader._ocr(im); check(False,'timeout')
    except ocrworker.OcrFailed as e: check(True,'timeout gives a plain message: '+str(e)[:60])
    ocrworker.shutdown()
