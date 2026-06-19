// ════════════════════════════════════════════════════════
//  STORE & AREA MASTER DATA  (generated from DATA_STORE_AREA.xlsm)
//  168 สาขา / 12 เขต (Area)
//  แยกไฟล์นี้ออกจาก index.html เพื่อให้ดูแล/อัปเดตข้อมูลสาขาได้ง่าย
// ════════════════════════════════════════════════════════

const STORES = [{"code":"001","name":"ลาดพร้าว","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"002","name":"แจ้งวัฒนะ","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"003","name":"ศรีนครินทร์","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"004","name":"บางบอน","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"005","name":"ชลบุรี","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"006","name":"เชียงใหม่ 1","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"007","name":"นครราชสีมา","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"008","name":"รังสิต","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"009","name":"หาดใหญ่","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"010","name":"อุดรธานี","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"011","name":"พิษณุโลก","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"012","name":"ขอนแก่น","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"013","name":"สุราษฎร์ธานี","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"014","name":"อุบลราชธานี","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"015","name":"ระยอง","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"016","name":"นครสวรรค์","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"017","name":"จรัญสนิทวงศ์","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"018","name":"สาทร","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"019","name":"นครปฐม","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"020","name":"สุรินทร์","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"021","name":"สามเสน","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"022","name":"นครศรีธรรมราช","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"023","name":"เชียงราย","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"024","name":"สกลนคร","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"025","name":"สุพรรณบุรี","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"026","name":"จันทบุรี","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"027","name":"ภูเก็ต","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"028","name":"ร้อยเอ็ด","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"029","name":"ตรัง","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"030","name":"สระแก้ว","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"031","name":"เกาะสมุย","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"032","name":"บุรีรัมย์","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"033","name":"ศรีสะเกษ","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"034","name":"ลำพูน","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"035","name":"กระบี่","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"036","name":"เพชรบุรี","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"037","name":"ชัยภูมิ","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"038","name":"สระบุรี","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"039","name":"ปราณบุรี","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"040","name":"ฉะเชิงเทรา","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"041","name":"เชียงใหม่ 2","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"042","name":"รามอินทรา","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"043","name":"ชุมพร","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"044","name":"พัทยา","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"045","name":"กำแพงเพชร","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"046","name":"กาญจนบุรี","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"047","name":"ลพบุรี","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"048","name":"หนองคาย","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"049","name":"ราชบุรี","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"050","name":"แม่ริม","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"051","name":"อยุธยา","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"052","name":"ลำปาง","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"053","name":"หัวหิน","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"054","name":"คลองหลวง","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"055","name":"เลย","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"056","name":"เพชรบูรณ์","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"057","name":"บางพลี","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"058","name":"มุกดาหาร","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"059","name":"สตูล","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"060","name":"ตราด","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"061","name":"ชุมแพ","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"062","name":"ราไวย์","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"063","name":"นครพนม","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"064","name":"เกาะพงัน","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"065","name":"บึงกาฬ","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"066","name":"พัทยาเหนือ","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"067","name":"แม่สาย","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"068","name":"ศาลายา","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"069","name":"พัทลุง","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"070","name":"สุโขทัย","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"071","name":"ป่าตอง","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"072","name":"สมุทรสาคร","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"073","name":"แม่สอด","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"074","name":"ปากช่อง","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"075","name":"ถลาง","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"076","name":"ระนอง","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"077","name":"ละไม","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"078","name":"กัลปพฤกษ์","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"079","name":"ยโสธร","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"080","name":"มหาสารคาม","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"081","name":"ฝาง","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"082","name":"นครนายก","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"083","name":"นครอินทร์","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"084","name":"บ้านเพ","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"085","name":"ทุ่งสง","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"086","name":"ศรีนครินทร์ 2","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"087","name":"พะเยา","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"089","name":"พิษณุโลก 2","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"091","name":"Frozen Shop ตลาดเมืองใหม่","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"095","name":"Frozen Shop ศรีราชา","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"096","name":"ทาวน์อิน ทาวน์","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"100","name":"แพร่","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"101","name":"เกาะช้าง","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"102","name":"นครราชสีมา 2","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"103","name":"น่าน","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"104","name":"อ่าวนาง","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"105","name":"กะรน","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"106","name":"วารินชำราบ","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"107","name":"หนองบัวลำภู","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"108","name":"หนองจอก","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"109","name":"แหลมฉบัง","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"110","name":"ประจวบคีรีขันธ์","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"111","name":"เพชรเกษม","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"113","name":"วังหิน","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"114","name":"สิงห์บุรี","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"115","name":"บางบัวทอง","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"116","name":"กาฬสินธุ์","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"117","name":"อุดมสุข","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"118","name":"รามคำแหง","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"119","name":"พิจิตร","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"120","name":"ปทุมธานี","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"121","name":"บดินทรเดชา","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"122","name":"ประชาอุทิศ","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"123","name":"สุขุมวิท 71","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"124","name":"นวมินทร์ 70","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"125","name":"ชะอำ","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"126","name":"อ่อนนุช","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"127","name":"สุขสวัสดิ์","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"128","name":"กบินทร์บุรี","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"129","name":"ลาดกระบัง","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"130","name":"นาทองเจริญ","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"131","name":"บ่อวิน","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"132","name":"สัตหีบ","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"133","name":"รามคำแหง 24","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"134","name":"อมตะนคร","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"135","name":"บางคอแหลม","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"136","name":"ขอนแก่น 2","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"137","name":"วงศกร 2","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"138","name":"เหม่งจ๋าย","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"139","name":"สุขุมวิท 22","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"140","name":"ถนนจันทน์","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"141","name":"ลำลูกกา","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"142","name":"แพรกษา","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"143","name":"ประดิษฐ์มนธูรรม","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"144","name":"ตลาดรุ่งโรจน์","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"145","name":"พงษ์เพชร","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"146","name":"อุตรดิตถ์","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"147","name":"เมืองทอง","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"148","name":"เลียบคลองสอง","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"149","name":"อ้อมน้อย","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"150","name":"สนามบินน้ำ","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"151","name":"เทพรักษ์","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"152","name":"สมุทรสงคราม","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"153","name":"เวียงสระ","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"154","name":"ปราจีนบุรี","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"155","name":"ปิ่นเกล้า","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"156","name":"สมุทรปราการ","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"157","name":"นครราชสีมา 3","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"158","name":"นครสวรรค์ 2 (พรหมนิมิต)","areaId":"AREA09","areaManager":"ผ่องสิรี คำแสงดี"},{"code":"159","name":"อุดรธานี 2","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"160","name":"มหาชัย","areaId":"AREA12","areaManager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"},{"code":"161","name":"ขอนแก่น 3","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"162","name":"อมตะนคร 2","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"163","name":"สงขลา","areaId":"AREA07","areaManager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"code":"164","name":"ชัยนาท","areaId":"AREA06","areaManager":"ศิรดา พฤกษตระกูล"},{"code":"165","name":"ถนนศรีอยุธยา","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"166","name":"ราไวย์ 2","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"167","name":"เชียงใหม่ (จอมทอง)","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"168","name":"บ้านบึง","areaId":"AREA03","areaManager":"วัตรภู กาญจนะ"},{"code":"169","name":"พังงา","areaId":"AREA10","areaManager":"เสนอ แช่มรัมย์"},{"code":"170","name":"อำนาจเจริญ","areaId":"AREA11","areaManager":"อุไรวรรณ นิทรัพย์"},{"code":"171","name":"จอหอ","areaId":"AREA05","areaManager":"กานดา ประเสริฐ"},{"code":"172","name":"บ้านไผ่","areaId":"AREA08","areaManager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"code":"301","name":"พระราม 4","areaId":"AREA02","areaManager":"ฐิติกานต์ พูลสวัสดิ์"},{"code":"303","name":"ศิริมังคลาจารย์","areaId":"AREA04","areaManager":"สุภานันท์ จันลาเศษ"},{"code":"350","name":"รามอินทรา ก.ม. 4","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"351","name":"ซิโนพาร์ค","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"},{"code":"352","name":"พัฒนาการ","areaId":"AREA01","areaManager":"อรอนงค์ แสงไฟ"}];

const AREAS = [{"id":"AREA01","manager":"อรอนงค์ แสงไฟ"},{"id":"AREA02","manager":"ฐิติกานต์ พูลสวัสดิ์"},{"id":"AREA03","manager":"วัตรภู กาญจนะ"},{"id":"AREA04","manager":"สุภานันท์ จันลาเศษ"},{"id":"AREA05","manager":"กานดา ประเสริฐ"},{"id":"AREA06","manager":"ศิรดา พฤกษตระกูล"},{"id":"AREA07","manager":"ไซนาญ เลิศอริยะพงษ์กุล"},{"id":"AREA08","manager":"ปัณณวิชญ์ ปฐมวัฒนานุรักษ์"},{"id":"AREA09","manager":"ผ่องสิรี คำแสงดี"},{"id":"AREA10","manager":"เสนอ แช่มรัมย์"},{"id":"AREA11","manager":"อุไรวรรณ นิทรัพย์"},{"id":"AREA12","manager":"ธิติวัฒน์ ยั่งยืนทิวตัถ์"}];

// ════════════════════════════════════════════════════════
//  USER ACCOUNTS (Username / Password)
//  - admin        : เห็นทุกสาขา แก้ไข/ลบรายการได้ทุกรายการ
//  - area01..12    : เห็นข้อมูลทุกสาขาในเขตของตน (อ่านอย่างเดียว แก้ไข/ลบไม่ได้)
//  - store001..352 : เห็น/บันทึกข้อมูลเฉพาะสาขาของตนเอง
//  รหัสผ่านเริ่มต้นตั้งตามรูปแบบ Store{รหัสสาขา}@2026 / Area{ลำดับ}@2026
//  ผู้ดูแลระบบ (admin) สามารถเปลี่ยนรหัสผ่านได้ภายหลังผ่านหน้า 'จัดการผู้ใช้งาน'
// ════════════════════════════════════════════════════════

const USERS = {
  "admin": {
    "password": "Admin@2026",
    "role": "admin",
    "name": "ผู้ดูแลระบบ",
    "storeCode": null,
    "areaId": null
  },
  "area01": {
    "password": "Area01@2026",
    "role": "area",
    "name": "อรอนงค์ แสงไฟ",
    "storeCode": null,
    "areaId": "AREA01"
  },
  "area02": {
    "password": "Area02@2026",
    "role": "area",
    "name": "ฐิติกานต์ พูลสวัสดิ์",
    "storeCode": null,
    "areaId": "AREA02"
  },
  "area03": {
    "password": "Area03@2026",
    "role": "area",
    "name": "วัตรภู กาญจนะ",
    "storeCode": null,
    "areaId": "AREA03"
  },
  "area04": {
    "password": "Area04@2026",
    "role": "area",
    "name": "สุภานันท์ จันลาเศษ",
    "storeCode": null,
    "areaId": "AREA04"
  },
  "area05": {
    "password": "Area05@2026",
    "role": "area",
    "name": "กานดา ประเสริฐ",
    "storeCode": null,
    "areaId": "AREA05"
  },
  "area06": {
    "password": "Area06@2026",
    "role": "area",
    "name": "ศิรดา พฤกษตระกูล",
    "storeCode": null,
    "areaId": "AREA06"
  },
  "area07": {
    "password": "Area07@2026",
    "role": "area",
    "name": "ไซนาญ เลิศอริยะพงษ์กุล",
    "storeCode": null,
    "areaId": "AREA07"
  },
  "area08": {
    "password": "Area08@2026",
    "role": "area",
    "name": "ปัณณวิชญ์ ปฐมวัฒนานุรักษ์",
    "storeCode": null,
    "areaId": "AREA08"
  },
  "area09": {
    "password": "Area09@2026",
    "role": "area",
    "name": "ผ่องสิรี คำแสงดี",
    "storeCode": null,
    "areaId": "AREA09"
  },
  "area10": {
    "password": "Area10@2026",
    "role": "area",
    "name": "เสนอ แช่มรัมย์",
    "storeCode": null,
    "areaId": "AREA10"
  },
  "area11": {
    "password": "Area11@2026",
    "role": "area",
    "name": "อุไรวรรณ นิทรัพย์",
    "storeCode": null,
    "areaId": "AREA11"
  },
  "area12": {
    "password": "Area12@2026",
    "role": "area",
    "name": "ธิติวัฒน์ ยั่งยืนทิวตัถ์",
    "storeCode": null,
    "areaId": "AREA12"
  },
  "store001": {
    "password": "Store001@2026",
    "role": "store",
    "name": "ลาดพร้าว",
    "storeCode": "001",
    "areaId": "AREA01"
  },
  "store002": {
    "password": "Store002@2026",
    "role": "store",
    "name": "แจ้งวัฒนะ",
    "storeCode": "002",
    "areaId": "AREA02"
  },
  "store003": {
    "password": "Store003@2026",
    "role": "store",
    "name": "ศรีนครินทร์",
    "storeCode": "003",
    "areaId": "AREA01"
  },
  "store004": {
    "password": "Store004@2026",
    "role": "store",
    "name": "บางบอน",
    "storeCode": "004",
    "areaId": "AREA02"
  },
  "store005": {
    "password": "Store005@2026",
    "role": "store",
    "name": "ชลบุรี",
    "storeCode": "005",
    "areaId": "AREA03"
  },
  "store006": {
    "password": "Store006@2026",
    "role": "store",
    "name": "เชียงใหม่ 1",
    "storeCode": "006",
    "areaId": "AREA04"
  },
  "store007": {
    "password": "Store007@2026",
    "role": "store",
    "name": "นครราชสีมา",
    "storeCode": "007",
    "areaId": "AREA05"
  },
  "store008": {
    "password": "Store008@2026",
    "role": "store",
    "name": "รังสิต",
    "storeCode": "008",
    "areaId": "AREA06"
  },
  "store009": {
    "password": "Store009@2026",
    "role": "store",
    "name": "หาดใหญ่",
    "storeCode": "009",
    "areaId": "AREA07"
  },
  "store010": {
    "password": "Store010@2026",
    "role": "store",
    "name": "อุดรธานี",
    "storeCode": "010",
    "areaId": "AREA08"
  },
  "store011": {
    "password": "Store011@2026",
    "role": "store",
    "name": "พิษณุโลก",
    "storeCode": "011",
    "areaId": "AREA09"
  },
  "store012": {
    "password": "Store012@2026",
    "role": "store",
    "name": "ขอนแก่น",
    "storeCode": "012",
    "areaId": "AREA08"
  },
  "store013": {
    "password": "Store013@2026",
    "role": "store",
    "name": "สุราษฎร์ธานี",
    "storeCode": "013",
    "areaId": "AREA10"
  },
  "store014": {
    "password": "Store014@2026",
    "role": "store",
    "name": "อุบลราชธานี",
    "storeCode": "014",
    "areaId": "AREA11"
  },
  "store015": {
    "password": "Store015@2026",
    "role": "store",
    "name": "ระยอง",
    "storeCode": "015",
    "areaId": "AREA03"
  },
  "store016": {
    "password": "Store016@2026",
    "role": "store",
    "name": "นครสวรรค์",
    "storeCode": "016",
    "areaId": "AREA09"
  },
  "store017": {
    "password": "Store017@2026",
    "role": "store",
    "name": "จรัญสนิทวงศ์",
    "storeCode": "017",
    "areaId": "AREA02"
  },
  "store018": {
    "password": "Store018@2026",
    "role": "store",
    "name": "สาทร",
    "storeCode": "018",
    "areaId": "AREA02"
  },
  "store019": {
    "password": "Store019@2026",
    "role": "store",
    "name": "นครปฐม",
    "storeCode": "019",
    "areaId": "AREA12"
  },
  "store020": {
    "password": "Store020@2026",
    "role": "store",
    "name": "สุรินทร์",
    "storeCode": "020",
    "areaId": "AREA11"
  },
  "store021": {
    "password": "Store021@2026",
    "role": "store",
    "name": "สามเสน",
    "storeCode": "021",
    "areaId": "AREA02"
  },
  "store022": {
    "password": "Store022@2026",
    "role": "store",
    "name": "นครศรีธรรมราช",
    "storeCode": "022",
    "areaId": "AREA07"
  },
  "store023": {
    "password": "Store023@2026",
    "role": "store",
    "name": "เชียงราย",
    "storeCode": "023",
    "areaId": "AREA04"
  },
  "store024": {
    "password": "Store024@2026",
    "role": "store",
    "name": "สกลนคร",
    "storeCode": "024",
    "areaId": "AREA08"
  },
  "store025": {
    "password": "Store025@2026",
    "role": "store",
    "name": "สุพรรณบุรี",
    "storeCode": "025",
    "areaId": "AREA06"
  },
  "store026": {
    "password": "Store026@2026",
    "role": "store",
    "name": "จันทบุรี",
    "storeCode": "026",
    "areaId": "AREA03"
  },
  "store027": {
    "password": "Store027@2026",
    "role": "store",
    "name": "ภูเก็ต",
    "storeCode": "027",
    "areaId": "AREA10"
  },
  "store028": {
    "password": "Store028@2026",
    "role": "store",
    "name": "ร้อยเอ็ด",
    "storeCode": "028",
    "areaId": "AREA11"
  },
  "store029": {
    "password": "Store029@2026",
    "role": "store",
    "name": "ตรัง",
    "storeCode": "029",
    "areaId": "AREA07"
  },
  "store030": {
    "password": "Store030@2026",
    "role": "store",
    "name": "สระแก้ว",
    "storeCode": "030",
    "areaId": "AREA03"
  },
  "store031": {
    "password": "Store031@2026",
    "role": "store",
    "name": "เกาะสมุย",
    "storeCode": "031",
    "areaId": "AREA10"
  },
  "store032": {
    "password": "Store032@2026",
    "role": "store",
    "name": "บุรีรัมย์",
    "storeCode": "032",
    "areaId": "AREA05"
  },
  "store033": {
    "password": "Store033@2026",
    "role": "store",
    "name": "ศรีสะเกษ",
    "storeCode": "033",
    "areaId": "AREA11"
  },
  "store034": {
    "password": "Store034@2026",
    "role": "store",
    "name": "ลำพูน",
    "storeCode": "034",
    "areaId": "AREA04"
  },
  "store035": {
    "password": "Store035@2026",
    "role": "store",
    "name": "กระบี่",
    "storeCode": "035",
    "areaId": "AREA07"
  },
  "store036": {
    "password": "Store036@2026",
    "role": "store",
    "name": "เพชรบุรี",
    "storeCode": "036",
    "areaId": "AREA12"
  },
  "store037": {
    "password": "Store037@2026",
    "role": "store",
    "name": "ชัยภูมิ",
    "storeCode": "037",
    "areaId": "AREA05"
  },
  "store038": {
    "password": "Store038@2026",
    "role": "store",
    "name": "สระบุรี",
    "storeCode": "038",
    "areaId": "AREA06"
  },
  "store039": {
    "password": "Store039@2026",
    "role": "store",
    "name": "ปราณบุรี",
    "storeCode": "039",
    "areaId": "AREA12"
  },
  "store040": {
    "password": "Store040@2026",
    "role": "store",
    "name": "ฉะเชิงเทรา",
    "storeCode": "040",
    "areaId": "AREA03"
  },
  "store041": {
    "password": "Store041@2026",
    "role": "store",
    "name": "เชียงใหม่ 2",
    "storeCode": "041",
    "areaId": "AREA04"
  },
  "store042": {
    "password": "Store042@2026",
    "role": "store",
    "name": "รามอินทรา",
    "storeCode": "042",
    "areaId": "AREA01"
  },
  "store043": {
    "password": "Store043@2026",
    "role": "store",
    "name": "ชุมพร",
    "storeCode": "043",
    "areaId": "AREA10"
  },
  "store044": {
    "password": "Store044@2026",
    "role": "store",
    "name": "พัทยา",
    "storeCode": "044",
    "areaId": "AREA03"
  },
  "store045": {
    "password": "Store045@2026",
    "role": "store",
    "name": "กำแพงเพชร",
    "storeCode": "045",
    "areaId": "AREA09"
  },
  "store046": {
    "password": "Store046@2026",
    "role": "store",
    "name": "กาญจนบุรี",
    "storeCode": "046",
    "areaId": "AREA12"
  },
  "store047": {
    "password": "Store047@2026",
    "role": "store",
    "name": "ลพบุรี",
    "storeCode": "047",
    "areaId": "AREA06"
  },
  "store048": {
    "password": "Store048@2026",
    "role": "store",
    "name": "หนองคาย",
    "storeCode": "048",
    "areaId": "AREA08"
  },
  "store049": {
    "password": "Store049@2026",
    "role": "store",
    "name": "ราชบุรี",
    "storeCode": "049",
    "areaId": "AREA12"
  },
  "store050": {
    "password": "Store050@2026",
    "role": "store",
    "name": "แม่ริม",
    "storeCode": "050",
    "areaId": "AREA04"
  },
  "store051": {
    "password": "Store051@2026",
    "role": "store",
    "name": "อยุธยา",
    "storeCode": "051",
    "areaId": "AREA06"
  },
  "store052": {
    "password": "Store052@2026",
    "role": "store",
    "name": "ลำปาง",
    "storeCode": "052",
    "areaId": "AREA04"
  },
  "store053": {
    "password": "Store053@2026",
    "role": "store",
    "name": "หัวหิน",
    "storeCode": "053",
    "areaId": "AREA12"
  },
  "store054": {
    "password": "Store054@2026",
    "role": "store",
    "name": "คลองหลวง",
    "storeCode": "054",
    "areaId": "AREA06"
  },
  "store055": {
    "password": "Store055@2026",
    "role": "store",
    "name": "เลย",
    "storeCode": "055",
    "areaId": "AREA08"
  },
  "store056": {
    "password": "Store056@2026",
    "role": "store",
    "name": "เพชรบูรณ์",
    "storeCode": "056",
    "areaId": "AREA09"
  },
  "store057": {
    "password": "Store057@2026",
    "role": "store",
    "name": "บางพลี",
    "storeCode": "057",
    "areaId": "AREA01"
  },
  "store058": {
    "password": "Store058@2026",
    "role": "store",
    "name": "มุกดาหาร",
    "storeCode": "058",
    "areaId": "AREA11"
  },
  "store059": {
    "password": "Store059@2026",
    "role": "store",
    "name": "สตูล",
    "storeCode": "059",
    "areaId": "AREA07"
  },
  "store060": {
    "password": "Store060@2026",
    "role": "store",
    "name": "ตราด",
    "storeCode": "060",
    "areaId": "AREA03"
  },
  "store061": {
    "password": "Store061@2026",
    "role": "store",
    "name": "ชุมแพ",
    "storeCode": "061",
    "areaId": "AREA08"
  },
  "store062": {
    "password": "Store062@2026",
    "role": "store",
    "name": "ราไวย์",
    "storeCode": "062",
    "areaId": "AREA10"
  },
  "store063": {
    "password": "Store063@2026",
    "role": "store",
    "name": "นครพนม",
    "storeCode": "063",
    "areaId": "AREA08"
  },
  "store064": {
    "password": "Store064@2026",
    "role": "store",
    "name": "เกาะพงัน",
    "storeCode": "064",
    "areaId": "AREA10"
  },
  "store065": {
    "password": "Store065@2026",
    "role": "store",
    "name": "บึงกาฬ",
    "storeCode": "065",
    "areaId": "AREA08"
  },
  "store066": {
    "password": "Store066@2026",
    "role": "store",
    "name": "พัทยาเหนือ",
    "storeCode": "066",
    "areaId": "AREA03"
  },
  "store067": {
    "password": "Store067@2026",
    "role": "store",
    "name": "แม่สาย",
    "storeCode": "067",
    "areaId": "AREA04"
  },
  "store068": {
    "password": "Store068@2026",
    "role": "store",
    "name": "ศาลายา",
    "storeCode": "068",
    "areaId": "AREA12"
  },
  "store069": {
    "password": "Store069@2026",
    "role": "store",
    "name": "พัทลุง",
    "storeCode": "069",
    "areaId": "AREA07"
  },
  "store070": {
    "password": "Store070@2026",
    "role": "store",
    "name": "สุโขทัย",
    "storeCode": "070",
    "areaId": "AREA09"
  },
  "store071": {
    "password": "Store071@2026",
    "role": "store",
    "name": "ป่าตอง",
    "storeCode": "071",
    "areaId": "AREA10"
  },
  "store072": {
    "password": "Store072@2026",
    "role": "store",
    "name": "สมุทรสาคร",
    "storeCode": "072",
    "areaId": "AREA12"
  },
  "store073": {
    "password": "Store073@2026",
    "role": "store",
    "name": "แม่สอด",
    "storeCode": "073",
    "areaId": "AREA09"
  },
  "store074": {
    "password": "Store074@2026",
    "role": "store",
    "name": "ปากช่อง",
    "storeCode": "074",
    "areaId": "AREA05"
  },
  "store075": {
    "password": "Store075@2026",
    "role": "store",
    "name": "ถลาง",
    "storeCode": "075",
    "areaId": "AREA10"
  },
  "store076": {
    "password": "Store076@2026",
    "role": "store",
    "name": "ระนอง",
    "storeCode": "076",
    "areaId": "AREA10"
  },
  "store077": {
    "password": "Store077@2026",
    "role": "store",
    "name": "ละไม",
    "storeCode": "077",
    "areaId": "AREA10"
  },
  "store078": {
    "password": "Store078@2026",
    "role": "store",
    "name": "กัลปพฤกษ์",
    "storeCode": "078",
    "areaId": "AREA02"
  },
  "store079": {
    "password": "Store079@2026",
    "role": "store",
    "name": "ยโสธร",
    "storeCode": "079",
    "areaId": "AREA11"
  },
  "store080": {
    "password": "Store080@2026",
    "role": "store",
    "name": "มหาสารคาม",
    "storeCode": "080",
    "areaId": "AREA05"
  },
  "store081": {
    "password": "Store081@2026",
    "role": "store",
    "name": "ฝาง",
    "storeCode": "081",
    "areaId": "AREA04"
  },
  "store082": {
    "password": "Store082@2026",
    "role": "store",
    "name": "นครนายก",
    "storeCode": "082",
    "areaId": "AREA03"
  },
  "store083": {
    "password": "Store083@2026",
    "role": "store",
    "name": "นครอินทร์",
    "storeCode": "083",
    "areaId": "AREA02"
  },
  "store084": {
    "password": "Store084@2026",
    "role": "store",
    "name": "บ้านเพ",
    "storeCode": "084",
    "areaId": "AREA03"
  },
  "store085": {
    "password": "Store085@2026",
    "role": "store",
    "name": "ทุ่งสง",
    "storeCode": "085",
    "areaId": "AREA07"
  },
  "store086": {
    "password": "Store086@2026",
    "role": "store",
    "name": "ศรีนครินทร์ 2",
    "storeCode": "086",
    "areaId": "AREA01"
  },
  "store087": {
    "password": "Store087@2026",
    "role": "store",
    "name": "พะเยา",
    "storeCode": "087",
    "areaId": "AREA04"
  },
  "store089": {
    "password": "Store089@2026",
    "role": "store",
    "name": "พิษณุโลก 2",
    "storeCode": "089",
    "areaId": "AREA09"
  },
  "store091": {
    "password": "Store091@2026",
    "role": "store",
    "name": "Frozen Shop ตลาดเมืองใหม่",
    "storeCode": "091",
    "areaId": "AREA04"
  },
  "store095": {
    "password": "Store095@2026",
    "role": "store",
    "name": "Frozen Shop ศรีราชา",
    "storeCode": "095",
    "areaId": "AREA03"
  },
  "store096": {
    "password": "Store096@2026",
    "role": "store",
    "name": "ทาวน์อิน ทาวน์",
    "storeCode": "096",
    "areaId": "AREA02"
  },
  "store100": {
    "password": "Store100@2026",
    "role": "store",
    "name": "แพร่",
    "storeCode": "100",
    "areaId": "AREA04"
  },
  "store101": {
    "password": "Store101@2026",
    "role": "store",
    "name": "เกาะช้าง",
    "storeCode": "101",
    "areaId": "AREA03"
  },
  "store102": {
    "password": "Store102@2026",
    "role": "store",
    "name": "นครราชสีมา 2",
    "storeCode": "102",
    "areaId": "AREA05"
  },
  "store103": {
    "password": "Store103@2026",
    "role": "store",
    "name": "น่าน",
    "storeCode": "103",
    "areaId": "AREA04"
  },
  "store104": {
    "password": "Store104@2026",
    "role": "store",
    "name": "อ่าวนาง",
    "storeCode": "104",
    "areaId": "AREA07"
  },
  "store105": {
    "password": "Store105@2026",
    "role": "store",
    "name": "กะรน",
    "storeCode": "105",
    "areaId": "AREA10"
  },
  "store106": {
    "password": "Store106@2026",
    "role": "store",
    "name": "วารินชำราบ",
    "storeCode": "106",
    "areaId": "AREA11"
  },
  "store107": {
    "password": "Store107@2026",
    "role": "store",
    "name": "หนองบัวลำภู",
    "storeCode": "107",
    "areaId": "AREA08"
  },
  "store108": {
    "password": "Store108@2026",
    "role": "store",
    "name": "หนองจอก",
    "storeCode": "108",
    "areaId": "AREA01"
  },
  "store109": {
    "password": "Store109@2026",
    "role": "store",
    "name": "แหลมฉบัง",
    "storeCode": "109",
    "areaId": "AREA03"
  },
  "store110": {
    "password": "Store110@2026",
    "role": "store",
    "name": "ประจวบคีรีขันธ์",
    "storeCode": "110",
    "areaId": "AREA12"
  },
  "store111": {
    "password": "Store111@2026",
    "role": "store",
    "name": "เพชรเกษม",
    "storeCode": "111",
    "areaId": "AREA02"
  },
  "store113": {
    "password": "Store113@2026",
    "role": "store",
    "name": "วังหิน",
    "storeCode": "113",
    "areaId": "AREA01"
  },
  "store114": {
    "password": "Store114@2026",
    "role": "store",
    "name": "สิงห์บุรี",
    "storeCode": "114",
    "areaId": "AREA06"
  },
  "store115": {
    "password": "Store115@2026",
    "role": "store",
    "name": "บางบัวทอง",
    "storeCode": "115",
    "areaId": "AREA02"
  },
  "store116": {
    "password": "Store116@2026",
    "role": "store",
    "name": "กาฬสินธุ์",
    "storeCode": "116",
    "areaId": "AREA11"
  },
  "store117": {
    "password": "Store117@2026",
    "role": "store",
    "name": "อุดมสุข",
    "storeCode": "117",
    "areaId": "AREA01"
  },
  "store118": {
    "password": "Store118@2026",
    "role": "store",
    "name": "รามคำแหง",
    "storeCode": "118",
    "areaId": "AREA01"
  },
  "store119": {
    "password": "Store119@2026",
    "role": "store",
    "name": "พิจิตร",
    "storeCode": "119",
    "areaId": "AREA09"
  },
  "store120": {
    "password": "Store120@2026",
    "role": "store",
    "name": "ปทุมธานี",
    "storeCode": "120",
    "areaId": "AREA06"
  },
  "store121": {
    "password": "Store121@2026",
    "role": "store",
    "name": "บดินทรเดชา",
    "storeCode": "121",
    "areaId": "AREA01"
  },
  "store122": {
    "password": "Store122@2026",
    "role": "store",
    "name": "ประชาอุทิศ",
    "storeCode": "122",
    "areaId": "AREA02"
  },
  "store123": {
    "password": "Store123@2026",
    "role": "store",
    "name": "สุขุมวิท 71",
    "storeCode": "123",
    "areaId": "AREA01"
  },
  "store124": {
    "password": "Store124@2026",
    "role": "store",
    "name": "นวมินทร์ 70",
    "storeCode": "124",
    "areaId": "AREA01"
  },
  "store125": {
    "password": "Store125@2026",
    "role": "store",
    "name": "ชะอำ",
    "storeCode": "125",
    "areaId": "AREA12"
  },
  "store126": {
    "password": "Store126@2026",
    "role": "store",
    "name": "อ่อนนุช",
    "storeCode": "126",
    "areaId": "AREA01"
  },
  "store127": {
    "password": "Store127@2026",
    "role": "store",
    "name": "สุขสวัสดิ์",
    "storeCode": "127",
    "areaId": "AREA02"
  },
  "store128": {
    "password": "Store128@2026",
    "role": "store",
    "name": "กบินทร์บุรี",
    "storeCode": "128",
    "areaId": "AREA03"
  },
  "store129": {
    "password": "Store129@2026",
    "role": "store",
    "name": "ลาดกระบัง",
    "storeCode": "129",
    "areaId": "AREA01"
  },
  "store130": {
    "password": "Store130@2026",
    "role": "store",
    "name": "นาทองเจริญ",
    "storeCode": "130",
    "areaId": "AREA06"
  },
  "store131": {
    "password": "Store131@2026",
    "role": "store",
    "name": "บ่อวิน",
    "storeCode": "131",
    "areaId": "AREA03"
  },
  "store132": {
    "password": "Store132@2026",
    "role": "store",
    "name": "สัตหีบ",
    "storeCode": "132",
    "areaId": "AREA03"
  },
  "store133": {
    "password": "Store133@2026",
    "role": "store",
    "name": "รามคำแหง 24",
    "storeCode": "133",
    "areaId": "AREA01"
  },
  "store134": {
    "password": "Store134@2026",
    "role": "store",
    "name": "อมตะนคร",
    "storeCode": "134",
    "areaId": "AREA03"
  },
  "store135": {
    "password": "Store135@2026",
    "role": "store",
    "name": "บางคอแหลม",
    "storeCode": "135",
    "areaId": "AREA02"
  },
  "store136": {
    "password": "Store136@2026",
    "role": "store",
    "name": "ขอนแก่น 2",
    "storeCode": "136",
    "areaId": "AREA08"
  },
  "store137": {
    "password": "Store137@2026",
    "role": "store",
    "name": "วงศกร 2",
    "storeCode": "137",
    "areaId": "AREA01"
  },
  "store138": {
    "password": "Store138@2026",
    "role": "store",
    "name": "เหม่งจ๋าย",
    "storeCode": "138",
    "areaId": "AREA02"
  },
  "store139": {
    "password": "Store139@2026",
    "role": "store",
    "name": "สุขุมวิท 22",
    "storeCode": "139",
    "areaId": "AREA01"
  },
  "store140": {
    "password": "Store140@2026",
    "role": "store",
    "name": "ถนนจันทน์",
    "storeCode": "140",
    "areaId": "AREA02"
  },
  "store141": {
    "password": "Store141@2026",
    "role": "store",
    "name": "ลำลูกกา",
    "storeCode": "141",
    "areaId": "AREA06"
  },
  "store142": {
    "password": "Store142@2026",
    "role": "store",
    "name": "แพรกษา",
    "storeCode": "142",
    "areaId": "AREA01"
  },
  "store143": {
    "password": "Store143@2026",
    "role": "store",
    "name": "ประดิษฐ์มนธูรรม",
    "storeCode": "143",
    "areaId": "AREA01"
  },
  "store144": {
    "password": "Store144@2026",
    "role": "store",
    "name": "ตลาดรุ่งโรจน์",
    "storeCode": "144",
    "areaId": "AREA06"
  },
  "store145": {
    "password": "Store145@2026",
    "role": "store",
    "name": "พงษ์เพชร",
    "storeCode": "145",
    "areaId": "AREA02"
  },
  "store146": {
    "password": "Store146@2026",
    "role": "store",
    "name": "อุตรดิตถ์",
    "storeCode": "146",
    "areaId": "AREA09"
  },
  "store147": {
    "password": "Store147@2026",
    "role": "store",
    "name": "เมืองทอง",
    "storeCode": "147",
    "areaId": "AREA02"
  },
  "store148": {
    "password": "Store148@2026",
    "role": "store",
    "name": "เลียบคลองสอง",
    "storeCode": "148",
    "areaId": "AREA01"
  },
  "store149": {
    "password": "Store149@2026",
    "role": "store",
    "name": "อ้อมน้อย",
    "storeCode": "149",
    "areaId": "AREA12"
  },
  "store150": {
    "password": "Store150@2026",
    "role": "store",
    "name": "สนามบินน้ำ",
    "storeCode": "150",
    "areaId": "AREA02"
  },
  "store151": {
    "password": "Store151@2026",
    "role": "store",
    "name": "เทพรักษ์",
    "storeCode": "151",
    "areaId": "AREA01"
  },
  "store152": {
    "password": "Store152@2026",
    "role": "store",
    "name": "สมุทรสงคราม",
    "storeCode": "152",
    "areaId": "AREA12"
  },
  "store153": {
    "password": "Store153@2026",
    "role": "store",
    "name": "เวียงสระ",
    "storeCode": "153",
    "areaId": "AREA10"
  },
  "store154": {
    "password": "Store154@2026",
    "role": "store",
    "name": "ปราจีนบุรี",
    "storeCode": "154",
    "areaId": "AREA03"
  },
  "store155": {
    "password": "Store155@2026",
    "role": "store",
    "name": "ปิ่นเกล้า",
    "storeCode": "155",
    "areaId": "AREA02"
  },
  "store156": {
    "password": "Store156@2026",
    "role": "store",
    "name": "สมุทรปราการ",
    "storeCode": "156",
    "areaId": "AREA01"
  },
  "store157": {
    "password": "Store157@2026",
    "role": "store",
    "name": "นครราชสีมา 3",
    "storeCode": "157",
    "areaId": "AREA05"
  },
  "store158": {
    "password": "Store158@2026",
    "role": "store",
    "name": "นครสวรรค์ 2 (พรหมนิมิต)",
    "storeCode": "158",
    "areaId": "AREA09"
  },
  "store159": {
    "password": "Store159@2026",
    "role": "store",
    "name": "อุดรธานี 2",
    "storeCode": "159",
    "areaId": "AREA08"
  },
  "store160": {
    "password": "Store160@2026",
    "role": "store",
    "name": "มหาชัย",
    "storeCode": "160",
    "areaId": "AREA12"
  },
  "store161": {
    "password": "Store161@2026",
    "role": "store",
    "name": "ขอนแก่น 3",
    "storeCode": "161",
    "areaId": "AREA08"
  },
  "store162": {
    "password": "Store162@2026",
    "role": "store",
    "name": "อมตะนคร 2",
    "storeCode": "162",
    "areaId": "AREA03"
  },
  "store163": {
    "password": "Store163@2026",
    "role": "store",
    "name": "สงขลา",
    "storeCode": "163",
    "areaId": "AREA07"
  },
  "store164": {
    "password": "Store164@2026",
    "role": "store",
    "name": "ชัยนาท",
    "storeCode": "164",
    "areaId": "AREA06"
  },
  "store165": {
    "password": "Store165@2026",
    "role": "store",
    "name": "ถนนศรีอยุธยา",
    "storeCode": "165",
    "areaId": "AREA02"
  },
  "store166": {
    "password": "Store166@2026",
    "role": "store",
    "name": "ราไวย์ 2",
    "storeCode": "166",
    "areaId": "AREA10"
  },
  "store167": {
    "password": "Store167@2026",
    "role": "store",
    "name": "เชียงใหม่ (จอมทอง)",
    "storeCode": "167",
    "areaId": "AREA04"
  },
  "store168": {
    "password": "Store168@2026",
    "role": "store",
    "name": "บ้านบึง",
    "storeCode": "168",
    "areaId": "AREA03"
  },
  "store169": {
    "password": "Store169@2026",
    "role": "store",
    "name": "พังงา",
    "storeCode": "169",
    "areaId": "AREA10"
  },
  "store170": {
    "password": "Store170@2026",
    "role": "store",
    "name": "อำนาจเจริญ",
    "storeCode": "170",
    "areaId": "AREA11"
  },
  "store171": {
    "password": "Store171@2026",
    "role": "store",
    "name": "จอหอ",
    "storeCode": "171",
    "areaId": "AREA05"
  },
  "store172": {
    "password": "Store172@2026",
    "role": "store",
    "name": "บ้านไผ่",
    "storeCode": "172",
    "areaId": "AREA08"
  },
  "store301": {
    "password": "Store301@2026",
    "role": "store",
    "name": "พระราม 4",
    "storeCode": "301",
    "areaId": "AREA02"
  },
  "store303": {
    "password": "Store303@2026",
    "role": "store",
    "name": "ศิริมังคลาจารย์",
    "storeCode": "303",
    "areaId": "AREA04"
  },
  "store350": {
    "password": "Store350@2026",
    "role": "store",
    "name": "รามอินทรา ก.ม. 4",
    "storeCode": "350",
    "areaId": "AREA01"
  },
  "store351": {
    "password": "Store351@2026",
    "role": "store",
    "name": "ซิโนพาร์ค",
    "storeCode": "351",
    "areaId": "AREA01"
  },
  "store352": {
    "password": "Store352@2026",
    "role": "store",
    "name": "พัฒนาการ",
    "storeCode": "352",
    "areaId": "AREA01"
  }
};
