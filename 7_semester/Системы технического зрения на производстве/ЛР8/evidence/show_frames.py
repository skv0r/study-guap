import cv2, numpy as np
from pathlib import Path
import sys
root=Path.home()/'LR8_VM'/'runs'/sys.argv[1]
a=cv2.imread(str(root/'sample.png'))
b=cv2.imread(str(root/'sample_processed.png'))
if a is None or b is None: raise SystemExit('Missing frames')
w,h=496,372
out=np.full((h+90,2*w+38,3),245,np.uint8)
cv2.putText(out,'STZ8-Debian | '+sys.argv[1],(13,27),0,.76,(35,35,35),2)
for i,(im,label) in enumerate(((a,'Input frame'),(b,'After grayscale and Gaussian blur'))):
    x=13+i*(w+12)
    out[52:52+h,x:x+w]=cv2.resize(im,(w,h),interpolation=cv2.INTER_AREA)
    cv2.putText(out,label,(x,52+h+27),0,.58,(35,35,35),1,cv2.LINE_AA)
cv2.namedWindow('LR8 | saved captures',cv2.WINDOW_AUTOSIZE)
cv2.imshow('LR8 | saved captures',out)
cv2.moveWindow('LR8 | saved captures',100,125)
cv2.waitKey(9000)