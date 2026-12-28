from run import *
C={}
C['anh2']=(['**Câu 5:** Điều nào sau đây là không đúng?','A. Đơn vị đo điện tích trong hệ SI là culông (C).','B. Điện tích có hai loại: điện tích dương và điện tích âm.','C. Dụng cụ để đo điện tích của một vật lớn hay bé là ampe kế.','D. Cu-lông dùng cân dây xoắn để đo lực tĩnh điện.',
 '','Câu 7. **(TK 21)** Điện tích của một electron có giá trị là','A. [[9,1.10-31]]C B. [[6,1.10-19]]C C. [[-1,6.10-19]]C D. [[-1,9.10-31]]C',
 'Câu 9 Một vật có khối lượng m','A. là cặp lực trực đối\tB. là cặp lực cân bằng','C. luôn cùng chiều.   D. có độ lớn khác nhau'],
 ['Câu 1. Điều nào sau đây là không đúng?','A. Đơn vị đo điện tích trong hệ SI là culông (C).','B. Điện tích có hai loại: điện tích dương và điện tích âm.','C. Dụng cụ để đo điện tích của một vật lớn hay bé là ampe kế.','D. Cu-lông dùng cân dây xoắn để đo lực tĩnh điện.',
 'Câu 2. (TK 21) Điện tích của một electron có giá trị là','A. [9,1.10-31]C→B. [6,1.10-19]C→C. [-1,6.10-19]C→D. [-1,9.10-31]C',
 'Câu 3. Một vật có khối lượng m','A. là cặp lực trực đối→B. là cặp lực cân bằng→C. luôn cùng chiều.→D. có độ lớn khác nhau'])
C['tuAdenB']=(['Câu 1: Xe chạy','A. từ A đến B.','B. từ B đến C. Sau đó quay lại D. rồi dừng','C. từ C','D. không'],
 ['Câu 1. Xe chạy','A. từ A đến B.→B. từ B đến C. Sau đó quay lại D. rồi dừng','C. từ C→D. không'])
C['motdong']=(['Câu 1: Xe chạy','A. từ A đến B. B. từ B đến C. C. từ C đến D. D. đứng yên'],['Câu 1. Xe chạy','A. từ A đến B.→B. từ B đến C.→C. từ C đến D.→D. đứng yên'])
C['list']=(['@QĐề một','@A[[x=1]]','@Ab','@Ac','@Ad','@QĐề hai','@Aa dài','@Ab','@Ac','@Ad'],['Câu 1. Đề một','A. [x=1]→B. b→C. c→D. d','Câu 2. Đề hai','A. a dài→B. b→C. c→D. d'])
C['seq']=(['Câu {{17}}. Tính v','A) 1\vB) 2\vC) 3\vD) 4'],['Câu 1. Tính v','A. 1→B. 2→C. 3→D. 4'])
C['tronDoan']=(['Câu 1. Chọn đáp án\vA. 1\tB. 2\tC. 3\tD. 4','Câu 2. Điểm A. Nối với B. Rồi C. và D. xong nhé'],['Câu 1. Chọn đáp án','A. 1→B. 2→C. 3→D. 4','Câu 2. Điểm A. Nối với B. Rồi C. và D. xong nhé'])
C['khac']=(['PHẦN I. TRẮC NGHIỆM','Dùng cho câu 1 và 2','Câu 1 và câu 2 dùng chung hình','Câu 1. x','@TA. 5','@TB. 6','A. 1','B. 2','<<100>>','C. 3','D. 4','PHẦN II. ĐÚNG SAI','Câu 1. Xét','a) đúng','b) sai','','Lời giải','A. nhầm','','----- HẾT -----','Câu 1. A'],
 ['PHẦN I. TRẮC NGHIỆM','Dùng cho câu 1 và 2','Câu 1 và câu 2 dùng chung hình','Câu 1. x','A. 5','B. 6','A. 1','B. 2','/','C. 3','D. 4','PHẦN II. ĐÚNG SAI','Câu 2. Xét','a) đúng','b) sai','','Lời giải','A. nhầm','','----- HẾT -----','Câu 1. A'])
C['eqdinh']=(['Câu 1. F là','A. [[F=k]]B. [[F=2k]]  C. [[F=3k]]\tD.[[F=4k]]'],['Câu 1. F là','A. [F=k]→B. [F=2k]→C. [F=3k]→D. [F=4k]'])
C['2cot']=(['Câu 1. F','A. một đáp án dài vừa vừa thôi','B. hai đáp án dài vừa vừa thôi','C. 3','D. 4'],['Câu 1. F','A. một đáp án dài vừa vừa thôi→B. hai đáp án dài vừa vừa thôi','C. 3→D. 4'])
C['hep']=(['Câu 1. F','@NA. đáp án một ở','@NB. đáp án hai ở','@NC. đáp án ba ở','@ND. đáp án bốn'],['Câu 1. F','A. đáp án một ở→B. đáp án hai ở','C. đáp án ba ở→D. đáp án bốn'])
C['neo']=(['Câu 1. F','@S','A. 1','','B. 2','C. 3','D. 4'],None)
bad=0
for n,(i,o) in C.items():
    d=mk(i);m,r=go(d)
    if o is not None and r!=o: bad+=1;print('SAI',n);[print('   ',x) for x in r]
    r2=go(d)[1]
    if r2!=r: bad+=1;print('CHAY LAN 2 KHAC',n,r2)
    if n in('khac','neo'): print(n,repr(m),r)
d=mk(['PHẦN I','Câu 3. a','A. 1 B. 2 C. 3 D. 4','Câu 4. b','PHẦN II','Câu 1. c','Câu 2. d']);print(go(d,True)[1])
d=mk(['Câu 1. x','__A__. 1\t~~B~~. 2\tC. 3\tD. 4','Câu 2. y','__~~A.~~__ 1\t__~~B.~~__ 2\t__~~C.~~__ 3\t__~~D.~~__ 4']);go(d)
print([(c.c,c.f['u'],c.f['col'],c.f['b']) for c in d.ch if c.c in'ABCD\t'])
print('so ca sai:',bad)
