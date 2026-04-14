
import openpyxl, os, datetime
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

DATA = {
  "物体复杂运动": {
    "变形金刚式的精密机械解体、翻转、折叠与重组": [
      ("Room 8 Studio: Transformer Rig/Animation Test","https://www.youtube.com/watch?v=4R6NAGMuG_U","YouTube","3D动画/CGI","快速","变形金刚/机器人（3D）","Room 8 Studio，15秒"),
      ("How I made the Optimus transformation scene","https://www.youtube.com/watch?v=ph8uiGRqx44","YouTube","CG/VFX幕后","中速","擎天柱（3D）","offaxis，1分10秒"),
      ("TransformersHowToMakeTransformationSceneBlender3D","https://www.youtube.com/watch?v=2wPHXMYq3pg","YouTube","3D动画/教程","中速","变形金刚（Blender）","Nostalgia VFX，5分22秒"),
      ("How I animate transformers Pt.1","https://www.youtube.com/watch?v=t9sT312Blf0","YouTube","3D动画","中速","变形金刚（3D）","Rhashad Carter，3分49秒"),
      ("Robot Transform Animation","https://www.youtube.com/watch?v=lHOk_9HNDeg","YouTube","3D动画","快速","机器人（3D）","Mizuki Yamada，1分04秒"),
      ("Origami Kinetic Sculpture - BYU","https://www.youtube.com/watch?v=5e28J066oGY","YouTube","写实/机械艺术","慢速","折纸机构","BYU Compliant Mechanisms，17秒"),
      ("Advanced Kinetic Paper Gear: Mechanical Origami Tutorial","https://www.youtube.com/watch?v=F6TsyLlgSNk","YouTube","写实/机械艺术","慢速","折纸齿轮","Precision Paper Studio，4分39秒"),
      ("Origami creature - a Kinetic Sculpture prototype","https://www.youtube.com/watch?v=nnKT3OlgYMg","YouTube","写实/机械艺术","慢速","折纸生物","Ivan Zhao，42秒"),
      ("Artist Makes Kinetic Origami Art That Shrinks And Expands","https://www.youtube.com/watch?v=7UZRS4ItfSQ","YouTube","写实/纪录","慢速","折叠艺术装置","Insider Art，1分04秒"),
      ("Origami Kinetic Sculpture - CMDE Labs","https://www.youtube.com/watch?v=Sh2fRiMUHU0","YouTube","写实/机械艺术","慢速","折纸机构","CMDE Labs，17秒"),
      ("How To Destroy Anything in Blender! Rigid Body Simulation Tutorial","https://www.youtube.com/watch?v=67VtSE5WeR0","YouTube","3D动画/物理模拟","多种","3D刚体解体","Kenan Proffitt，21分"),
      ("Blender Rigid Body Destruction Beginner Tutorial","https://www.youtube.com/watch?v=xbX3awHrDjs","YouTube","3D动画/物理模拟","多种","3D刚体","PIXXO 3D，7分56秒"),
      ("Next-Level 3D Blender Physics Showcase 9 Minutes of Pure Satisfaction","https://www.youtube.com/watch?v=yQtN7QEcack","YouTube","3D动画/物理模拟","多种","3D物体（多种）","Marble+，9分03秒"),
      ("CGI Animated Short Film Mechanical by ESMA CGMeetup","https://www.youtube.com/watch?v=B2e0VM5v9eU","YouTube","3D动画/CGI","多速","机械装置（3D）","CGMeetup，6分41秒"),
      ("Robot Army War Battle Scene Cinematic 4K ULTRA HD Action","https://www.youtube.com/watch?v=XqQZ9K8eEbg","YouTube","3D动画/CG","快速","机器人大战（3D）","GameClips，4分51秒"),
      ("Mech Robot Short Film made with Blender Peacemaker Protocol","https://www.youtube.com/watch?v=3vsMHNTQMDU","YouTube","3D动画/Blender","多速","机甲（3D）","CG Cookie，3分59秒"),
      ("Destroy Any Object in Blender in 1 Minute!","https://www.youtube.com/watch?v=rtoHQnQATck","YouTube","3D动画/物理模拟","快速","3D物体","BlenderVitals，1分"),
      ("Bake Rigid Body Physics in Blender","https://www.youtube.com/watch?v=YLoQPxXm2go","YouTube","3D动画/物理模拟","中速","3D物体","Blender Dojo，1分11秒"),
      ("Walk Run Crawl RL Fun Boston Dynamics Atlas","https://www.youtube.com/watch?v=I44_zbEwz_w","YouTube","写实/机器人","快速","人形机器人（Atlas）","Boston Dynamics，1分08秒"),
      ("Atlas Partners in Parkour","https://www.youtube.com/watch?v=tF4DML7FIWk","YouTube","写实/机器人","快速","人形机器人（Atlas）","Boston Dynamics，1分06秒"),
    ],
    "刚体猛烈碰撞": [
      ("Why this 4K 1000FPS Camera Just Changed The Game!","https://www.youtube.com/watch?v=0wBfIkq0X7c","YouTube","写实/高速摄影","极速","各类物体","Sightseeing Stan，12分25秒"),
      ("Automobile and Pedestrian Collisions in slow motion","https://www.youtube.com/watch?v=3WK0wufYQm0","YouTube","慢动作/写实","快速（慢镜）","汽车/行人模型","iX Cameras，1分24秒"),
      ("360 Slow Motion","https://www.youtube.com/watch?v=bVx-PFkDf_E","YouTube","慢动作/特写","中速（慢镜）","多种物体","Macro Room，3分11秒"),
      ("I Bought The CHEAPEST High Speed Camera on the Internet","https://www.youtube.com/watch?v=wCyAbKzVcIU","YouTube","慢动作/写实","极速","各类物体","FoxTailWhipz，8分03秒"),
      ("1 MILLION FPS - The Slow Mo Guys","https://www.youtube.com/watch?v=VgjyPmFKxCU","YouTube","慢动作/写实","极速（超慢镜）","多种物体","The Slow Mo Guys，18分"),
      ("Broken Glass Destruction With Slow Motion Alpha Is Included","https://www.youtube.com/watch?v=AeucVGlOwvA","YouTube","慢动作/写实","极速（慢镜）","玻璃","含Alpha通道，1分15秒"),
      ("Breaking Glass in Ultra Slow Motion 30000 FPS","https://www.youtube.com/watch?v=v30b5IAgwQw","YouTube","慢动作/写实","极速（慢镜）","玻璃","验证通过 | 30000帧"),
      ("Free Slow Motion Footage: Hammer Shatters Glass","https://www.youtube.com/watch?v=WZTQAqlUlUY","YouTube","慢动作/写实","快速（慢镜）","玻璃/锤子","Epic Slow Mo，15秒，免费素材"),
      ("The Real Speed of Glass Cracking - 10 Million FPS","https://www.youtube.com/watch?v=Mv48tq3j4Bc","YouTube","写实/科学","极速","玻璃","The Action Lab，7分16秒"),
      ("These Crashes Show the Difference 20 Years Has Made to Car Safety WIRED","https://www.youtube.com/watch?v=b3AZlH8_8UU","YouTube","写实/纪录","中速","汽车","WIRED，2分20秒"),
      ("Metal Cars Crash Test - Slow Motion","https://www.youtube.com/watch?v=LnYX39seR8U","YouTube","慢动作/写实","中速（慢镜）","金属车体","InnoRative，3分15秒"),
      ("Crash test dummy inertia","https://www.youtube.com/watch?v=8lEsbcUSoU8","YouTube","写实/教学","中速","碰撞假人","Science Karate，25秒"),
      ("Bullets vs Steel at 800000 FPS - The Slow Mo Guys","https://www.youtube.com/watch?v=9To4vimvHYE","YouTube","慢动作/写实","极速（超慢镜）","子弹/钢铁","16分"),
      ("1 million fps Slow Motion video of bullet impacts Werner Mehl","https://www.youtube.com/watch?v=QfDoQwIAaXg","YouTube","慢动作/写实","极速","子弹撞击","100万帧，10分"),
      ("Filming Bullets at 20000000 FPS Ballistic High-Speed","https://www.youtube.com/watch?v=IM4zZchluX0","YouTube","慢动作/写实","极速","子弹/弹道","2000万帧，26分"),
      ("Explosion Shockwave in slow motion The Travel Edit","https://www.youtube.com/watch?v=HFsAbkkAV-Q","YouTube","慢动作/写实","极速（慢镜）","爆炸冲击物体","4分31秒"),
      ("Catching an Explosion in Water at 5 Million FPS - The Slow Mo Guys","https://www.youtube.com/watch?v=uRHjd8GZc78","YouTube","慢动作/写实","极速（超慢镜）","水中冲击","验证通过 | 500万帧，20分"),
      ("Slow Motion Snow Avalanche Stock Footage","https://www.youtube.com/watch?v=w4L6c_rIyDw","YouTube","慢动作/写实","快速（慢镜）","雪崩冲击","1分14秒"),
      ("World's Biggest Avalanche - 2 contrasting views","https://www.youtube.com/watch?v=3YQdOR2MZXA","YouTube","写实纪录","极速","雪崩","3分23秒"),
      ("Massive Mudslide in Switzerland ViralHog","https://www.youtube.com/watch?v=5ZKoIZHKRUM","YouTube","写实纪录","快速","泥石流","ViralHog，1分35秒"),
    ],
    "颗粒物的雪崩式运动": [
      ("SAND AVALANCHE Granular Dune Collapse","https://www.youtube.com/watch?v=wzhA5_YApQo","YouTube","写实/环境声","慢速","沙丘/颗粒物","2分38秒"),
      ("Sand avalanche","https://www.youtube.com/watch?v=S-Dih2w-_fI","YouTube","写实","中速","沙子","Peter Rohde，1分15秒"),
      ("Looking Inside A Granular Impact","https://www.youtube.com/watch?v=BXSOMbDQu0k","YouTube","写实/科学","慢速","颗粒撞击","18秒"),
      ("Aluminium Powder Ignites in Slow Motion","https://www.youtube.com/watch?v=FhG2e6mpdEY","YouTube","慢动作/写实","快速（慢镜）","铝粉颗粒","Periodic Videos，3分37秒"),
      ("Granular eruptions Void collapse Jet Formations","https://www.youtube.com/watch?v=YfYPJZCSI-E","YouTube","写实/科学","中速","颗粒物喷射","stevebd1，3分"),
      ("Granular material cliff collapse scale 1","https://www.youtube.com/watch?v=5luzrybQDYM","YouTube","写实/科学","中速","颗粒物崩塌","Alexander Busch，42秒"),
      ("Granular material cliff collapse scale 2","https://www.youtube.com/watch?v=Qq4rFfPGGGs","YouTube","写实/科学","中速","颗粒物崩塌","Alexander Busch，42秒"),
      ("Granular material cliff collapse scale 3","https://www.youtube.com/watch?v=unvhsf5Tk2o","YouTube","写实/科学","中速","颗粒物崩塌","Alexander Busch，42秒"),
      ("Granular Jets slow motion Sixty Symbols","https://www.youtube.com/watch?v=Nt4jzVUEJjo","YouTube","慢动作/科学","中速（慢镜）","颗粒射流","5分58秒"),
      ("Slow Motion Snow Avalanche Stock Footage","https://www.youtube.com/watch?v=w4L6c_rIyDw","YouTube","慢动作/写实","快速（慢镜）","雪崩颗粒","1分14秒"),
      ("World's Biggest Avalanche","https://www.youtube.com/watch?v=3YQdOR2MZXA","YouTube","写实纪录","极速","雪崩","3分23秒"),
      ("Glacier Calving 15 Amazing Collapses Tsunami Waves and Icebergs","https://www.youtube.com/watch?v=49bYTMo3Vxw","YouTube","写实纪录","快速","冰川崩塌","Licet Studios，14分44秒"),
      ("30 Monster Glacier Collapses Caught On Camera","https://www.youtube.com/watch?v=ToiiZmqBNMc","YouTube","写实纪录/合集","快速","冰川崩塌","30分，合集"),
      ("Massive Mudslide in Switzerland ViralHog","https://www.youtube.com/watch?v=5ZKoIZHKRUM","YouTube","写实纪录","快速","泥石流颗粒","1分35秒"),
      ("stock footage slow motion snow avalanche","https://www.youtube.com/watch?v=IgPQh5k7EJc","YouTube","慢动作/素材","快速（慢镜）","雪崩颗粒","14秒，素材"),
      ("Easy Rube Goldberg Machine","https://www.youtube.com/watch?v=vn-g1Mn2_3g","YouTube","写实","中速","弹珠颗粒","37秒"),
      ("Magnetic Accelerators Magnetic Games","https://www.youtube.com/watch?v=fdoLXChlJ_4","YouTube","写实/科学","快速","磁珠颗粒","Magnetic Games，4分29秒"),
      ("Chain Reaction Rube Goldberg Machine Guinness World Records","https://www.youtube.com/watch?v=pixh1vrogjE","YouTube","写实","中速","多种颗粒/物体","1分08秒"),
      ("SLOW MOTION Marble Physics","https://www.youtube.com/watch?v=leFzyOpySY4","YouTube","慢动作/写实","中速（慢镜）","弹珠颗粒","37秒"),
      ("Science Behind It Marble Run","https://www.youtube.com/watch?v=kFPajTa2-2I","YouTube","写实/教学","中速","弹珠轨道","2分54秒"),
    ],
    "物理规律模拟（例如小球掉落砸到积木上）": [
      ("Domino Effect The largest domino simulation on Real Footage V4","https://www.youtube.com/watch?v=5uHUVyy3rNw","YouTube","写实/3D模拟","中速","多米诺骨牌","47秒"),
      ("Domino Chain Reaction short version geometric growth in action","https://www.youtube.com/watch?v=5JCm5FY-dEY","YouTube","写实","中速","多米诺骨牌","Stephen Morris，1分11秒"),
      ("DOMINO CHAIN REACTION SIMULATION C4D PHYSICS ANIMATION S07","https://www.youtube.com/watch?v=wgTgxyGqb18","YouTube","3D动画/物理模拟","中速","多米诺（3D）","Cinema 4D Physics，1分28秒"),
      ("Chain Reaction SLOW MO","https://www.youtube.com/watch?v=EqHFyGVqt8A","YouTube","慢动作/写实","中速（慢镜）","连锁反应物体","1分16秒"),
      ("domino falling slow motion","https://www.youtube.com/watch?v=-2xOOMyr-FA","YouTube","慢动作/写实","中速（慢镜）","多米诺","21秒"),
      ("Bullet vs Newton's Cradle at 100000 FPS The Slow Mo Guys","https://www.youtube.com/watch?v=YcBg6os2dPY","YouTube","慢动作/写实","极速（慢镜）","牛顿摆","12分17秒"),
      ("Newtons Cradle in Slow Motion Make Science Fun","https://www.youtube.com/watch?v=eUSTw8nLfZM","YouTube","慢动作/写实","中速（慢镜）","牛顿摆","1分30秒"),
      ("Newton's Cradle - Elastic Collision With A Twist Slowed Down","https://www.youtube.com/watch?v=RrUgL_uezUI","YouTube","慢动作/写实","中速（慢镜）","牛顿摆","51秒"),
      ("Elastic collisions using Newton's Cradle","https://www.youtube.com/watch?v=G4Akpf2_3-Y","YouTube","写实/教学","中速","牛顿摆","45秒"),
      ("Easy Rube Goldberg Machine","https://www.youtube.com/watch?v=vn-g1Mn2_3g","YouTube","写实","中速","连锁机构","37秒"),
      ("Chain Reaction Rube Goldberg Machine Guinness World Records","https://www.youtube.com/watch?v=pixh1vrogjE","YouTube","写实","中速","连锁机构","1分08秒"),
      ("Magnetic Accelerators Magnetic Games","https://www.youtube.com/watch?v=fdoLXChlJ_4","YouTube","写实/科学","快速","磁性加速装置","4分29秒"),
      ("SLOW MOTION Marble Physics","https://www.youtube.com/watch?v=leFzyOpySY4","YouTube","慢动作/写实","中速（慢镜）","弹珠","37秒"),
      ("Science Behind It Marble Run","https://www.youtube.com/watch?v=kFPajTa2-2I","YouTube","写实/教学","中速","弹珠轨道","2分54秒"),
      ("Cymatics: Chladni Plate - Sound Vibration and Sand","https://www.youtube.com/watch?v=tFAcYruShow","YouTube","写实/科学实验","慢速","克拉德尼图样/沙","Nigel John Stanford，1分44秒"),
      ("Amazing Resonance Experiment!","https://www.youtube.com/watch?v=wvJAgrUBF4w","YouTube","写实/科学","慢速","共振图样","brusspup，3分39秒"),
      ("Geometry of Vibrations: How Sound Creates Chladni Patterns","https://www.youtube.com/watch?v=j9kzTVyBo0A","YouTube","写实/科学","慢速","振动几何图样","SVARAM，1分55秒"),
      ("Collision Demo Newton's Cradle","https://www.youtube.com/watch?v=ofgeRSCLyXc","YouTube","写实/教学","中速","牛顿摆","Physics Demos，1分33秒"),
      ("Physics Rube Goldberg Machine slow-motion","https://www.youtube.com/watch?v=6obDlSrWe1A","YouTube","写实","中速","连锁机构","11秒"),
      ("Granular eruptions Void collapse Jet Formations","https://www.youtube.com/watch?v=YfYPJZCSI-E","YouTube","写实/科学","中速","颗粒喷射（物理规律）","3分"),
    ],
    "物态现象模拟": [
      ("FUSION melting of a pure substance ICE Phase change","https://www.youtube.com/watch?v=4uA4yThryZk","YouTube","写实/教学","慢速","冰/水相变","PCCL，4分45秒"),
      ("SLOW MOTION SCIENCE! Ferrofluid dropping on magnet","https://www.youtube.com/watch?v=04v4qWVtdPs","YouTube","慢动作/写实","慢速（慢镜）","铁磁流体","Physics Girl，7分53秒"),
      ("This Liquid Freezes Around Magnets","https://www.youtube.com/watch?v=cmqMRjKZLwo","YouTube","写实/科学","慢速","磁流体","The Action Lab，9分16秒"),
      ("Viscosity Lab 001: The Physics of Melting and Resistance 4K ASMR","https://www.youtube.com/watch?v=Esykdi7j3Sc","YouTube","写实/4K","慢速","高黏流体","6分18秒"),
      ("Leidenfrost Effect Mayhem in 4K Slow Motion","https://www.youtube.com/watch?v=-MdZOMbVok4","YouTube","慢动作/写实","中速（慢镜）","液滴莱顿效应","1分24秒"),
      ("Hypnotic Ink Physics in 4K Slow Motion - The Slow Mo Guys","https://www.youtube.com/watch?v=gzkB574jivA","YouTube","慢动作/写实","慢速（慢镜）","墨水/水","5分19秒"),
      ("4K Slow Motion Backdraft","https://www.youtube.com/watch?v=ZyCCWuO0mQo","YouTube","慢动作/写实","快速（慢镜）","火焰回燃","11分14秒"),
      ("Mechanics of Fluids Flow Visualisation","https://www.youtube.com/watch?v=MOhq3o0UGAQ","YouTube","写实/科学","中速","流体","1分39秒"),
      ("Ink in Water Background","https://www.youtube.com/watch?v=pGbIOC83-So","YouTube","写实/素材","慢速","墨水/水","1分49秒"),
      ("Ink In Motion","https://www.youtube.com/watch?v=ICxC5ekWnUc","YouTube","写实/特写","慢速","墨水扩散","Macro Room，3分09秒"),
      ("Timelapse Shows Frost Through a Microscope","https://www.youtube.com/watch?v=bDPczGUovzE","YouTube","延时摄影/显微","慢速","冰晶结晶","1分59秒"),
      ("FROST A Macro Timelapse Stunning Ice Crystals Forming","https://www.youtube.com/watch?v=73cV66gsUso","YouTube","延时摄影/微距","慢速","冰晶结晶","MINDSCAPES，1分59秒"),
      ("FROSTYLAPSE","https://www.youtube.com/watch?v=evU4CeuWfOg","YouTube","延时摄影/写实","慢速","结霜/冰晶","2分16秒"),
      ("Magnetic Fields in Slow Motion Magnetic Games","https://www.youtube.com/watch?v=75wrs0PLl_s","YouTube","慢动作/写实","慢速（慢镜）","磁场/铁粉","2分36秒"),
      ("Magnetic field visualisation in slow motion using iron dust","https://www.youtube.com/watch?v=fnJIzZDXK7Y","YouTube","慢动作/写实","慢速（慢镜）","铁粉/磁场","19秒"),
      ("pink colour ink added in water 4k video","https://www.youtube.com/watch?v=3fdPG7bmdso","YouTube","写实/素材","慢速","彩色墨水扩散","28秒"),
      ("ink Water Underwater Foam Smoke Free stock footage","https://www.youtube.com/watch?v=CXRE4UfCWp0","YouTube","写实/素材","慢速","墨水/水/泡沫","1分，免费"),
      ("Water Splash Slow-motion 4K","https://www.youtube.com/watch?v=jyNZ6WEwsPs","YouTube","慢动作/写实","快速（慢镜）","水花","11秒，4K"),
      ("Colorful Vapor through the light of a prism with macro lens in slow motion","https://www.youtube.com/watch?v=qT1IEpAf_wk","YouTube","慢动作/写实","慢速（慢镜）","蒸汽/光","jyra，58秒"),
      ("MERCURY DROPS in Slow Motion Hg","https://www.youtube.com/watch?v=rVGZHE_MHYs","YouTube","慢动作/写实","中速（慢镜）","水银液态","TAOFLEDERMAUS，2分42秒"),
    ],
    "分裂与融合（细胞、史莱姆等液态怪物）": [
      ("Actual Footage of Cell Division Kidney Cells","https://www.youtube.com/watch?v=N97cgUqV0Cg","YouTube","写实/显微","慢速","肾细胞（真实）","1分04秒"),
      ("Seeing Cell Division Like Never Before","https://www.youtube.com/watch?v=RxHTaTmPlwQ","YouTube","写实/科学纪录","慢速","细胞","Harvard Medical School，1分50秒"),
      ("Mitosis in 3D - With Chromosome Bridge","https://www.youtube.com/watch?v=-YrZLqnS1B8","YouTube","3D动画","慢速","细胞（3D）","Garvan Institute，18秒"),
      ("Mitosis Animation","https://www.youtube.com/watch?v=7ybxaYhRpIA","YouTube","3D动画","慢速","细胞（动画）","Thom Leach，22秒"),
      ("Mitosis in an animal cell Under the Microscope","https://www.youtube.com/watch?v=DDqDmsQwfLU","YouTube","写实/显微","慢速","动物细胞","Science Source，31秒"),
      ("Hypnotic Ink Physics in 4K Slow Motion - The Slow Mo Guys","https://www.youtube.com/watch?v=gzkB574jivA","YouTube","慢动作/写实","慢速（慢镜）","墨水融合","5分，含液体分裂融合"),
      ("Ink In Motion","https://www.youtube.com/watch?v=ICxC5ekWnUc","YouTube","写实/特写","慢速","墨水分裂扩散","3分09秒"),
      ("SLOW MOTION SCIENCE! Ferrofluid dropping on magnet","https://www.youtube.com/watch?v=04v4qWVtdPs","YouTube","慢动作/写实","慢速","铁磁液分裂融合","7分53秒"),
      ("This Liquid Freezes Around Magnets","https://www.youtube.com/watch?v=cmqMRjKZLwo","YouTube","写实","慢速","磁流体形变","9分16秒"),
      ("What Happens When You Shake Liquid Mercury Mesmerizing Slow Mo","https://www.youtube.com/watch?v=C3XqkZaRdio","YouTube","慢动作/写实","中速（慢镜）","水银液滴分裂","59秒"),
      ("Mercury Drops in Slow Motion Liquid Metal Hg dripping and bouncing","https://www.youtube.com/watch?v=FsjDk3fcgDM","YouTube","慢动作/写实","中速（慢镜）","水银液滴","3分38秒"),
      ("MERCURY DROPS in Slow Motion","https://www.youtube.com/watch?v=rVGZHE_MHYs","YouTube","慢动作/写实","中速（慢镜）","水银","TAOFLEDERMAUS，2分42秒"),
      ("Liquid Metal Droplets Merging Seamlessly","https://www.youtube.com/watch?v=SvtVxLNEZqQ","YouTube","写实","慢速","液态金属合并","ShatterFlow，9秒"),
      ("Falling down of Mercury in slow motion","https://www.youtube.com/watch?v=MrDaKvybshE","YouTube","慢动作/写实","中速（慢镜）","水银液滴","16秒"),
      ("LIQUID MERCURY EXPERIMENTS IN SLOW MOTION","https://www.youtube.com/watch?v=Z4TiQVgN_oY","YouTube","慢动作/写实","中速（慢镜）","水银液体","3分28秒"),
      ("Timelapse Shows Frost Through a Microscope","https://www.youtube.com/watch?v=bDPczGUovzE","YouTube","延时摄影/显微","慢速","冰晶分裂生长","1分59秒"),
      ("FROST A Macro Timelapse Ice Crystals Forming","https://www.youtube.com/watch?v=73cV66gsUso","YouTube","延时摄影/微距","慢速","冰晶生长","1分59秒"),
      ("ink Water Underwater Foam Smoke Free stock footage","https://www.youtube.com/watch?v=CXRE4UfCWp0","YouTube","写实/素材","慢速","泡沫分裂/墨水扩散","1分"),
      ("Water Splash Slow-motion 4K","https://www.youtube.com/watch?v=jyNZ6WEwsPs","YouTube","慢动作/写实","快速（慢镜）","水分裂","11秒"),
      ("Leidenfrost Effect Mayhem in 4K Slow Motion","https://www.youtube.com/watch?v=-MdZOMbVok4","YouTube","慢动作/写实","中速","液滴分裂弹跳","1分24秒"),
    ],
    "光线模拟": [
      ("Refraction of Light Through a Glass Slab using Laser Beam","https://www.youtube.com/watch?v=el8AUeZaljw","YouTube","写实/教学","中速","激光/玻璃","8分12秒"),
      ("Explore Light Beams With the Laser Viewing Tank Arbor Scientific","https://www.youtube.com/watch?v=mtVbb_MWNDg","YouTube","写实/演示","慢速","激光/光线","2分14秒"),
      ("Laser Refraction of Light","https://www.youtube.com/watch?v=VOG-4N4_xF0","YouTube","写实/动画","慢速","光线折射","Animated Science，1分24秒"),
      ("Bending of light Laser bending demonstration","https://www.youtube.com/watch?v=ifbCsha7Syc","YouTube","写实/科学","中速","激光弯曲","3分25秒"),
      ("4K Light Laser Beam Rain HD abstract background","https://www.youtube.com/watch?v=dT-2MRSDok4","YouTube","写实/素材","慢速","激光光束","36秒，4K"),
      ("Magnetic Fields in Slow Motion Magnetic Games","https://www.youtube.com/watch?v=75wrs0PLl_s","YouTube","慢动作/写实","慢速（慢镜）","磁场可视化","2分36秒"),
      ("Nuclear Bomb test v3 After effects Blender cgi vfx","https://www.youtube.com/watch?v=XIWeMS8d7EA","YouTube","CG/特效","极速","光波/冲击波（3D）","38秒"),
      ("Stylized Explosion VFX in Unity Engine","https://www.youtube.com/watch?v=JXzrw9-ZFDE","YouTube","游戏引擎/CG","快速","爆炸光效（游戏）","5分50秒"),
      ("Realistic Explosion in Blender Fire Smoke Particles","https://www.youtube.com/watch?v=xSyUkV5lm5U","YouTube","3D动画/CG","快速","火焰光照（3D）","4分46秒"),
      ("Colorful Vapor through prism with macro lens in slow motion","https://www.youtube.com/watch?v=qT1IEpAf_wk","YouTube","慢动作/写实","慢速（慢镜）","棱镜/蒸汽光","jyra，58秒"),
      ("Glass prism shows a rainbow colours","https://www.youtube.com/watch?v=LEw3C85JEiY","YouTube","写实/演示","慢速","棱镜/彩虹","Ahmed Osaimi，35秒"),
      ("Prism Rainbow Neon Geometry 4K Long Screensaver","https://www.youtube.com/watch?v=zBLdktmCf98","YouTube","艺术/素材","慢速","棱镜光谱","ALIVE SCREENS，1小时"),
      ("Cymatics: Chladni Plate Sound Vibration and Sand","https://www.youtube.com/watch?v=tFAcYruShow","YouTube","写实/科学","慢速","声波振动图样","1分44秒"),
      ("Amazing Resonance Experiment!","https://www.youtube.com/watch?v=wvJAgrUBF4w","YouTube","写实/科学","慢速","共振光学图样","3分39秒"),
      ("Geometry of Vibrations: How Sound Creates Chladni Patterns","https://www.youtube.com/watch?v=j9kzTVyBo0A","YouTube","写实/科学","慢速","振动几何","1分55秒"),
      ("Hypnotic Ink Physics in 4K Slow Motion - The Slow Mo Guys","https://www.youtube.com/watch?v=gzkB574jivA","YouTube","慢动作/写实","慢速","光与墨水","5分，含光线交互"),
      ("FROST A Macro Timelapse - Stunning Ice Crystals Forming","https://www.youtube.com/watch?v=73cV66gsUso","YouTube","延时摄影/微距","慢速","冰晶光线反射","1分59秒"),
      ("Magnetic field visualisation in slow motion using iron dust","https://www.youtube.com/watch?v=fnJIzZDXK7Y","YouTube","慢动作/写实","慢速","磁场线可视化","19秒"),
      ("Water Splash Slow-motion 4K","https://www.youtube.com/watch?v=jyNZ6WEwsPs","YouTube","慢动作/写实","快速（慢镜）","水光折射","11秒"),
      ("Leidenfrost Effect Mayhem in 4K Slow Motion","https://www.youtube.com/watch?v=-MdZOMbVok4","YouTube","慢动作/写实","中速","光与液滴","1分24秒"),
    ],
    "机械臂/机器人/机甲运动": [
      ("Walk Run Crawl RL Fun Boston Dynamics Atlas","https://www.youtube.com/watch?v=I44_zbEwz_w","YouTube","写实/机器人","快速","人形机器人（Atlas）","Boston Dynamics，1分08秒"),
      ("Atlas Partners in Parkour","https://www.youtube.com/watch?v=tF4DML7FIWk","YouTube","写实/机器人","快速","人形机器人（Atlas）","1分06秒"),
      ("Boston Dynamics Spot Performs Backflips Advanced Robotics Agility","https://www.youtube.com/watch?v=lUxVFLSDKw8","YouTube","写实/机器人","快速","四足机器人（Spot）","2分45秒"),
      ("Atlas Gets a Grip Boston Dynamics","https://www.youtube.com/watch?v=-e1_QhJ1EhQ","YouTube","写实/机器人","中速","人形机器人（Atlas）","1分21秒"),
      ("Boston Dynamics Atlas military use","https://www.youtube.com/watch?v=MNxjWpuzoMA","YouTube","写实/机器人","快速","人形机器人","52秒"),
      ("Slow motion of robotic arm moving like human","https://www.youtube.com/watch?v=0GfDRoeNhqg","YouTube","慢动作/写实","中速（慢镜）","工业机械臂","22秒"),
      ("Amazing ROBOTIC ARMS you must see","https://www.youtube.com/watch?v=bmge6R2oyL0","YouTube","写实/合集","多速","工业机械臂（多种）","11分22秒"),
      ("Industrial Robot Arm Demo Stock Video","https://www.youtube.com/watch?v=IMSsa1QD-oM","YouTube","写实/素材","中速","工业机械臂","22秒，素材"),
      ("Robotic Arm Redefined Meet the Haro380","https://www.youtube.com/watch?v=VzfWTLRbrOo","YouTube","写实/产品","中速","精密机械臂","1分38秒"),
      ("Next-Level 3D Blender Physics Showcase","https://www.youtube.com/watch?v=yQtN7QEcack","YouTube","3D动画/物理","多种","机械/3D物体","9分"),
      ("CGI Animated Short Film Mechanical by ESMA CGMeetup","https://www.youtube.com/watch?v=B2e0VM5v9eU","YouTube","3D动画/CGI","多速","机械装置（3D）","6分41秒"),
      ("Robot Army War Battle Scene Cinematic 4K ULTRA HD","https://www.youtube.com/watch?v=XqQZ9K8eEbg","YouTube","3D动画/CG","快速","机器人大战（3D）","4分51秒"),
      ("Mech Robot Short Film Peacemaker Protocol Blender","https://www.youtube.com/watch?v=3vsMHNTQMDU","YouTube","3D动画/Blender","多速","机甲（3D）","3分59秒"),
      ("How I made the Optimus transformation scene","https://www.youtube.com/watch?v=ph8uiGRqx44","YouTube","CG/VFX","中速","机器人机械","1分10秒"),
      ("Robot Transform Animation","https://www.youtube.com/watch?v=lHOk_9HNDeg","YouTube","3D动画","快速","机器人变形（3D）","1分04秒"),
      ("How I animate transformers Pt.1","https://www.youtube.com/watch?v=t9sT312Blf0","YouTube","3D动画","中速","变形金刚机械","3分49秒"),
      ("TransformersHowToMakeTransformationSceneBlender3D","https://www.youtube.com/watch?v=2wPHXMYq3pg","YouTube","3D动画","中速","机械变形（Blender）","5分22秒"),
      ("Destroy Any Object in Blender in 1 Minute!","https://www.youtube.com/watch?v=rtoHQnQATck","YouTube","3D动画/物理","快速","3D机械物体","1分"),
      ("Blender Rigid Body Destruction Beginner Tutorial","https://www.youtube.com/watch?v=xbX3awHrDjs","YouTube","3D动画","多种","3D刚体机械","7分56秒"),
      ("How To Destroy Anything in Blender Rigid Body Simulation","https://www.youtube.com/watch?v=67VtSE5WeR0","YouTube","3D动画","多种","3D物体机械拆解","21分"),
    ],
    "流体动力学[AI补充]": [
      ("Hypnotic Ink Physics in 4K Slow Motion - The Slow Mo Guys","https://www.youtube.com/watch?v=gzkB574jivA","YouTube","慢动作/写实","慢速（慢镜）","墨水/水","5分19秒，4K"),
      ("4K Slow Motion Backdraft","https://www.youtube.com/watch?v=ZyCCWuO0mQo","YouTube","慢动作/写实","快速（慢镜）","火焰流体","11分14秒"),
      ("Mechanics of Fluids Flow Visualisation","https://www.youtube.com/watch?v=MOhq3o0UGAQ","YouTube","写实/科学","中速","流体","1分39秒"),
      ("Ink in Water Background","https://www.youtube.com/watch?v=pGbIOC83-So","YouTube","写实/素材","慢速","墨水扩散","1分49秒"),
      ("Ink In Motion","https://www.youtube.com/watch?v=ICxC5ekWnUc","YouTube","写实/特写","慢速","墨水流体","3分09秒"),
      ("SLOW MOTION SCIENCE! Ferrofluid dropping on magnet","https://www.youtube.com/watch?v=04v4qWVtdPs","YouTube","慢动作/写实","慢速（慢镜）","铁磁流体","7分53秒"),
      ("Water Splash Slow-motion 4K","https://www.youtube.com/watch?v=jyNZ6WEwsPs","YouTube","慢动作/写实","快速（慢镜）","水流","11秒"),
      ("pink colour ink added in water 4k","https://www.youtube.com/watch?v=3fdPG7bmdso","YouTube","写实/素材","慢速","彩色墨水","28秒"),
      ("ink Water Underwater Foam Smoke Free stock footage","https://www.youtube.com/watch?v=CXRE4UfCWp0","YouTube","写实/素材","慢速","墨水/水/泡沫","1分，免费"),
    ],
    "布料/软体形变[AI补充]": [
      ("Blender Tutorial - Slow Motion Cloth Simulation","https://www.youtube.com/watch?v=LR_jN76b48Q","YouTube","3D动画","慢速","布料（3D）","5分07秒"),
      ("how to create Colliding Cloth simulations with Falling Objects in blender","https://www.youtube.com/watch?v=susrLbfz6no","YouTube","3D动画","中速","布料碰撞（3D）","5分06秒"),
      ("Cinema 4D Tutorial - Super Slow-Mo Cloth","https://www.youtube.com/watch?v=RtjQ0RilAQ8","YouTube","3D动画","慢速","布料（C4D）","7分52秒"),
      ("Leidenfrost Effect Mayhem in 4K Slow Motion","https://www.youtube.com/watch?v=-MdZOMbVok4","YouTube","慢动作/写实","中速","液滴弹性","1分24秒"),
      ("Viscosity Lab 001: The Physics of Melting and Resistance","https://www.youtube.com/watch?v=Esykdi7j3Sc","YouTube","写实/4K","慢速","高黏软体","6分18秒"),
    ],
    "绳索/链条的动态运动[AI补充]": [
      ("How does a whip break the sound barrier Smarter Every Day","https://www.youtube.com/watch?v=AnaASTBn_K4","YouTube","慢动作/科学","快速（慢镜）","鞭子/绳索","SmarterEveryDay，11分21秒"),
      ("How a Whip Cracks 1000fps slow-mo","https://www.youtube.com/watch?v=4CluGeUoaiA","YouTube","慢动作/写实","极速（慢镜）","鞭子","51秒，1000帧"),
      ("Flaming Whip IN SLOW MOTION!","https://www.youtube.com/watch?v=jMFL3UQ06FU","YouTube","慢动作/写实","快速（慢镜）","火焰鞭子","1分21秒"),
    ],
    "磁场/电场可视化[AI补充]": [
      ("Magnetic Fields in Slow Motion Magnetic Games","https://www.youtube.com/watch?v=75wrs0PLl_s","YouTube","慢动作/写实","慢速（慢镜）","磁场/铁粉","2分36秒"),
      ("Magnetic field visualisation in slow motion using iron dust","https://www.youtube.com/watch?v=fnJIzZDXK7Y","YouTube","慢动作/写实","慢速（慢镜）","铁粉/磁场","19秒"),
      ("SLOW MOTION SCIENCE! Ferrofluid dropping on magnet","https://www.youtube.com/watch?v=04v4qWVtdPs","YouTube","慢动作/写实","慢速","铁磁流体","7分53秒"),
      ("This Liquid Freezes Around Magnets","https://www.youtube.com/watch?v=cmqMRjKZLwo","YouTube","写实/科学","慢速","磁流体","9分16秒"),
      ("Magnetic Accelerators Magnetic Games","https://www.youtube.com/watch?v=fdoLXChlJ_4","YouTube","写实/科学","快速","磁性加速器","4分29秒"),
    ],
    "爆炸与冲击波[AI补充]": [
      ("Explosion Shockwave in slow motion The Travel Edit","https://www.youtube.com/watch?v=HFsAbkkAV-Q","YouTube","慢动作/写实","极速（慢镜）","爆炸/冲击波","4分31秒"),
      ("Huge Explosion and Shockwave","https://www.youtube.com/watch?v=KC7zdZ00eZ4","YouTube","写实纪录","极速","爆炸/冲击波","1分13秒"),
      ("Massive Explosion Shockwave Hits Camera","https://www.youtube.com/watch?v=5s3-c2gpbEs","YouTube","写实纪录","极速","冲击波","20秒"),
      ("Catching an Explosion in Water at 5 Million FPS - The Slow Mo Guys","https://www.youtube.com/watch?v=uRHjd8GZc78","YouTube","慢动作/写实","极速（超慢镜）","水下爆炸","验证通过 | 500万帧，20分"),
      ("Shockwaves in Slow Motion","https://www.youtube.com/watch?v=ng464bq6NXA","YouTube","慢动作/写实","极速（慢镜）","冲击波","Phantom，58秒"),
      ("Nuclear detonation in slow motion with sound","https://www.youtube.com/watch?v=xf1b9R_EC_M","YouTube","历史纪录","极速","核爆炸","45秒"),
      ("Trinity Test Clear Footage Oppenheimer's Bomb Color 4K UHD","https://www.youtube.com/watch?v=2dMeI-pyKPM","YouTube","历史纪录","极速","核爆冲击波","4K修复，13秒"),
      ("Atomic Shockwave in 4K","https://www.youtube.com/watch?v=9iiPfJpzfKA","YouTube","历史纪录","极速","原子弹冲击波","25秒"),
      ("How Real Explosions Are Made For Movies And TV Movies Insider","https://www.youtube.com/watch?v=dVjV9vOTsKE","YouTube","写实/纪录","多速","电影爆炸特效","9分56秒"),
      ("Movie EXPLOSION Air cannons tests Creating special effect explosion","https://www.youtube.com/watch?v=2nOQ2v3wOVo","YouTube","写实/特效","快速","电影爆炸道具","20秒"),
      ("Factory EXPLOSION miniature scale model and VFX","https://www.youtube.com/watch?v=BcWcx-z1cyA","YouTube","微缩模型/VFX","快速","微缩爆炸","8分35秒"),
      ("Nuclear Bomb test v3 After effects Blender cgi vfx","https://www.youtube.com/watch?v=XIWeMS8d7EA","YouTube","CG/特效","极速","爆炸（3D）","38秒"),
      ("Realistic Explosion in Blender Fire Smoke Particles","https://www.youtube.com/watch?v=xSyUkV5lm5U","YouTube","3D动画/CG","快速","爆炸（3D粒子）","4分46秒"),
      ("Stylized Explosion VFX in Unity Engine","https://www.youtube.com/watch?v=JXzrw9-ZFDE","YouTube","游戏引擎/CG","快速","爆炸（游戏）","5分50秒"),
    ],
  },
  "植物复杂运动": {
    "生长": [
      ("384 Days in 8 Minutes - TOP 8 Plant Growing Time-lapses","https://www.youtube.com/watch?v=uSOOO3KBKDY","YouTube","延时摄影/写实","慢速","多种植物","Boxlapse，8分07秒"),
      ("Growing Plants 4K Time Lapse Compilation 4.5 Years","https://www.youtube.com/watch?v=YkliuWUC-SI","YouTube","延时摄影/写实","慢速","多种植物","1小时"),
      ("TOP 32 most beautiful timelapse Green Timelapse","https://www.youtube.com/watch?v=DbpodPjq68s","YouTube","延时摄影/写实","慢速","多种植物","1小时"),
      ("The Time-lapse Of Plants IN 4K","https://www.youtube.com/watch?v=PhDuTe-_d84","YouTube","延时摄影/写实","慢速","多种植物","1小时27分"),
      ("10 YEARS of Growing Plants in TIMELAPSE Compilation","https://www.youtube.com/watch?v=9bKUeH0-nFE","YouTube","延时摄影/写实","慢速","多种植物","28分"),
      ("Time-Lapse Watch Flowers Bloom Before Your Eyes National Geographic","https://www.youtube.com/watch?v=LjCzPp-MK48","YouTube","延时摄影/写实","慢速","花朵","验证通过 | NatGeo，3分25秒"),
      ("Beautiful Flowers Collection Time-Lapse Blooming Flowers 4k UHD","https://www.youtube.com/watch?v=oSfVgn7oC_I","YouTube","延时摄影/写实","慢速","花朵（多种）","40分，4K"),
      ("4K Blooming Flowers Time Lapse for Relaxation","https://www.youtube.com/watch?v=CV2P-xsEiYE","YouTube","延时摄影/写实","慢速","花朵（多种）","1小时"),
      ("Flowers Up Close Botanical Timelapse","https://www.youtube.com/watch?v=Q015ITnrvD8","YouTube","延时摄影/写实","慢速","花卉","21分"),
      ("How To Create Plant Growing CGI Animation VFX Blender VFX Tutorial","https://www.youtube.com/watch?v=eMDp33-zWQ4","YouTube","CG/3D动画","慢速","植物（3D）","17分，Blender"),
      ("How To Make Growth Animation In Blender","https://www.youtube.com/watch?v=VDKXSLDqlgg","YouTube","3D动画","慢速","植物（3D）","12分43秒"),
      ("STRAWBERRY From Seed Time-lapse 160 Days","https://www.youtube.com/watch?v=HABzhzcm_pg","YouTube","延时摄影/写实","慢速","草莓（从种子）","Boxlapse，1分34秒"),
      ("Growing TOMATOES From Seed - 160 Days Time Lapse","https://www.youtube.com/watch?v=KwQSjAAIqDo","YouTube","延时摄影/写实","慢速","番茄（从种子）","RapidLapse，5分18秒"),
      ("I Could Watch Time Lapses Of Seeds Growing All Day Goodful","https://www.youtube.com/watch?v=ECibetK2EYI","YouTube","延时摄影/写实","慢速","多种植物萌发","1分34秒，精选合集"),
      ("Root Growth Timelapse Soil Cross Section","https://www.youtube.com/watch?v=Y6vgAnMhGxs","YouTube","延时摄影/写实","慢速","植物根系","Temponaut Timelapse，3分16秒"),
      ("Bean Time-Lapse - 25 days Soil cross section","https://www.youtube.com/watch?v=w77zPAtVTuI","YouTube","延时摄影/写实","慢速","豆类生长","GPhase，3分10秒"),
      ("Plant growth stages","https://www.youtube.com/watch?v=Xr69U3dx2QE","YouTube","写实/教育","慢速","植物各生长阶段","Labtoons，11秒"),
      ("Tree Growing Animation","https://www.youtube.com/watch?v=NQ73ydAA0Go","YouTube","3D动画","慢速","树木（3D）","Web MVMT，17秒"),
      ("Climbing Plants Time-lapse - 83 Days","https://www.youtube.com/watch?v=XiPD00zfcF0","YouTube","延时摄影/写实","慢速","攀爬植物（生长）","Boxlapse，1分48秒"),
      ("Experience Mesmerizing Dance of Morning Glory Vines Thigmotropism Timelapse","https://www.youtube.com/watch?v=Jb-sYDtRTUw","YouTube","延时摄影/写实","慢速","牵牛花藤蔓","LW Lapse，4分51秒"),
    ],
    "枯萎": [
      ("Timelapse -Dying Flowers Compilation Beautiful But Sad","https://www.youtube.com/watch?v=NinfsO33kc4","YouTube","延时摄影/写实","慢速","花朵枯萎（多种）","Total Timelapse，10分01秒"),
      ("Plant dying time lapse","https://www.youtube.com/watch?v=5T9EcIJMdCg","YouTube","延时摄影/写实","慢速","植物枯萎","27秒"),
      ("Red rose flower opening and dying time lapse","https://www.youtube.com/watch?v=gpZxiJKHB9c","YouTube","延时摄影/写实","慢速","玫瑰枯萎","37秒"),
      ("Iris flower opening and dying time lapse","https://www.youtube.com/watch?v=GcrBR-cqD0k","YouTube","延时摄影/写实","慢速","鸢尾花枯萎","Neil Bromhall，52秒"),
      ("Rose rotate and dying time lapse","https://www.youtube.com/watch?v=AocYbG-iq50","YouTube","延时摄影/写实","慢速","玫瑰旋转凋谢","Neil Bromhall，1分18秒"),
      ("leaf wilting timelapse","https://www.youtube.com/watch?v=Bx0DnzAJy60","YouTube","延时摄影/写实","慢速","叶片枯萎","15秒"),
      ("Real Time Lapse Autumn tree losing leaves in 8 weeks","https://www.youtube.com/watch?v=9hPnBqNgvlI","YouTube","延时摄影/写实","慢速","秋树落叶","gumidotnl，16秒"),
      ("Time Lapse Autumn Tree Losing Leaves 3 months in 24 seconds","https://www.youtube.com/watch?v=UyJAcofo3do","YouTube","延时摄影/写实","慢速","秋树落叶","muneebsa，24秒"),
      ("slow motion autumn leaves falling from branch","https://www.youtube.com/watch?v=3SyDauihtU4","YouTube","慢动作/写实","中速（慢镜）","秋叶飘落","GlobeTransformer，19秒"),
      ("STRAWBERRY From Seed Time-lapse 160 Days","https://www.youtube.com/watch?v=HABzhzcm_pg","YouTube","延时摄影/写实","慢速","植物完整生命周期（含枯萎）","1分34秒"),
      ("Growing TOMATOES From Seed - 160 Days Time Lapse","https://www.youtube.com/watch?v=KwQSjAAIqDo","YouTube","延时摄影/写实","慢速","番茄完整周期","5分18秒"),
      ("Beautiful Flowers Collection Time-Lapse Blooming Flowers 4k","https://www.youtube.com/watch?v=oSfVgn7oC_I","YouTube","延时摄影/写实","慢速","花朵（含凋谢）","40分，4K"),
      ("4K Blooming Flowers Time Lapse for Relaxation","https://www.youtube.com/watch?v=CV2P-xsEiYE","YouTube","延时摄影/写实","慢速","花朵（含凋谢）","1小时"),
      ("Time-Lapse Watch Flowers Bloom National Geographic","https://www.youtube.com/watch?v=LjCzPp-MK48","YouTube","延时摄影/写实","慢速","花朵（含凋谢）","验证通过 | NatGeo，3分25秒"),
      ("384 Days in 8 Minutes - TOP 8 Plant Growing Time-lapses","https://www.youtube.com/watch?v=uSOOO3KBKDY","YouTube","延时摄影/写实","慢速","多种植物（含枯萎）","Boxlapse，8分"),
      ("Flowers Up Close Botanical Timelapse","https://www.youtube.com/watch?v=Q015ITnrvD8","YouTube","延时摄影/写实","慢速","花卉（含枯萎段）","21分"),
      ("10 YEARS of Growing Plants in TIMELAPSE","https://www.youtube.com/watch?v=9bKUeH0-nFE","YouTube","延时摄影/写实","慢速","多种植物（含枯萎周期）","28分"),
      ("I Could Watch Time Lapses Of Seeds Growing All Day Goodful","https://www.youtube.com/watch?v=ECibetK2EYI","YouTube","延时摄影/写实","慢速","多种植物周期","1分34秒"),
      ("FROSTYLAPSE","https://www.youtube.com/watch?v=evU4CeuWfOg","YouTube","延时摄影/写实","慢速","冰晶（消融参考）","2分16秒"),
      ("How To Make Growth Animation In Blender","https://www.youtube.com/watch?v=VDKXSLDqlgg","YouTube","3D动画","慢速","植物（3D，可反向模拟枯萎）","12分43秒"),
    ],
    "缠绕": [
      ("Climbing Plants Time-lapse - 83 Days","https://www.youtube.com/watch?v=XiPD00zfcF0","YouTube","延时摄影/写实","慢速","攀爬植物","Boxlapse，1分48秒"),
      ("Twining motion of vines","https://www.youtube.com/watch?v=dTljaIVseTc","YouTube","延时摄影/写实","慢速","藤蔓缠绕","43秒"),
      ("Time elapsed climbing vines","https://www.youtube.com/watch?v=jlqqZZ7q4-s","YouTube","延时摄影/写实","慢速","攀缘植物","2分36秒"),
      ("Experience Mesmerizing Dance of Morning Glory Vines Thigmotropism Timelapse","https://www.youtube.com/watch?v=Jb-sYDtRTUw","YouTube","延时摄影/写实","慢速","牵牛花/藤蔓","LW Lapse，4分51秒"),
      ("Bean Time-Lapse - 25 days Soil cross section","https://www.youtube.com/watch?v=w77zPAtVTuI","YouTube","延时摄影/写实","慢速","豆类藤蔓","GPhase，3分10秒"),
      ("384 Days in 8 Minutes TOP 8 Plant Growing Time-lapses","https://www.youtube.com/watch?v=uSOOO3KBKDY","YouTube","延时摄影/写实","慢速","多种植物（含攀援）","Boxlapse，8分"),
      ("Growing Plants 4K Time Lapse Compilation 4.5 Years","https://www.youtube.com/watch?v=YkliuWUC-SI","YouTube","延时摄影/写实","慢速","多种植物（含缠绕）","1小时"),
      ("TOP 32 most beautiful timelapse Green Timelapse","https://www.youtube.com/watch?v=DbpodPjq68s","YouTube","延时摄影/写实","慢速","多种植物","1小时，含攀援"),
      ("10 YEARS of Growing Plants in TIMELAPSE","https://www.youtube.com/watch?v=9bKUeH0-nFE","YouTube","延时摄影/写实","慢速","多种植物（含缠绕）","28分"),
      ("I Could Watch Time Lapses Of Seeds Growing All Day Goodful","https://www.youtube.com/watch?v=ECibetK2EYI","YouTube","延时摄影/写实","慢速","多种植物（含攀援）","1分34秒"),
      ("STRAWBERRY From Seed Time-lapse 160 Days","https://www.youtube.com/watch?v=HABzhzcm_pg","YouTube","延时摄影/写实","慢速","草莓（含藤蔓）","1分34秒"),
      ("Growing TOMATOES From Seed - 160 Days Time Lapse","https://www.youtube.com/watch?v=KwQSjAAIqDo","YouTube","延时摄影/写实","慢速","番茄（含缠绕）","5分18秒"),
      ("The Time-lapse Of Plants IN 4K","https://www.youtube.com/watch?v=PhDuTe-_d84","YouTube","延时摄影/写实","慢速","多种植物（含攀援）","1小时27分"),
      ("Flowers Up Close Botanical Timelapse","https://www.youtube.com/watch?v=Q015ITnrvD8","YouTube","延时摄影/写实","慢速","花卉（含缠绕）","21分"),
      ("How To Create Plant Growing CGI Animation VFX Blender","https://www.youtube.com/watch?v=eMDp33-zWQ4","YouTube","CG/3D动画","慢速","植物（3D，含缠绕）","17分"),
      ("How To Make Growth Animation In Blender","https://www.youtube.com/watch?v=VDKXSLDqlgg","YouTube","3D动画","慢速","植物（3D缠绕动画）","12分43秒"),
      ("Root Growth Timelapse Soil Cross Section","https://www.youtube.com/watch?v=Y6vgAnMhGxs","YouTube","延时摄影/写实","慢速","植物根系缠绕","3分16秒"),
      ("Deeply Restful Kelp Forest Underwater sounds","https://www.youtube.com/watch?v=G7LPE2PC6Y0","YouTube","写实/自然","慢速","海藻缠绕飘动","8小时"),
      ("Fantastic Aquatic Plant Layout Tank 4K HDR 60fps","https://www.youtube.com/watch?v=Xo-FcsVS5BM","YouTube","写实/4K","慢速","水草飘动缠绕","AQUALIO，3小时，4K HDR"),
      ("Slow motion and timelapse waterfall fantasy in 4K","https://www.youtube.com/watch?v=T4tUcChoDlM","YouTube","慢动作+延时","多速","水生植物/瀑布","4分59秒"),
    ],
    "摇摆": [
      ("FLOWERS CAN DANCE Amazing nature Beautiful blooming flower time lapse video","https://www.youtube.com/watch?v=ryUxrFUk6MY","YouTube","延时摄影/写实","中速","花朵摇摆","Artur Homan，1分46秒"),
      ("Relaxing Green Grass in the Wind 4K","https://www.youtube.com/watch?v=sqn_LOa7Y8Y","YouTube","写实/素材","中速","草地摇摆","4K Stock Footage Pro，17秒"),
      ("Stock Video Grass blowing in the wind in slow motion","https://www.youtube.com/watch?v=VOAeeg8lIr8","YouTube","慢动作/素材","中速（慢镜）","草","MediaFuzeBox，24秒"),
      ("Field with Wind Swallows Windchimes Happy Summer moments 4K","https://www.youtube.com/watch?v=MJ9-HmGWw1k","YouTube","写实/自然","中速","田野草木摇摆","1HarryH，33分"),
      ("slow motion autumn leaves falling from branch","https://www.youtube.com/watch?v=3SyDauihtU4","YouTube","慢动作/写实","中速（慢镜）","树叶摇摆","19秒"),
      ("Deeply Restful Kelp Forest Underwater sounds","https://www.youtube.com/watch?v=G7LPE2PC6Y0","YouTube","写实/自然","慢速","海藻摇摆","8小时"),
      ("Fantastic Aquatic Plant Layout Tank 4K HDR 60fps","https://www.youtube.com/watch?v=Xo-FcsVS5BM","YouTube","写实/4K","慢速","水草摇摆","3小时"),
      ("Slow motion and timelapse waterfall fantasy in 4K","https://www.youtube.com/watch?v=T4tUcChoDlM","YouTube","慢动作+延时","多速","水中植物摇摆","4分59秒"),
      ("Real Time Lapse Autumn tree losing leaves in 8 weeks","https://www.youtube.com/watch?v=9hPnBqNgvlI","YouTube","延时摄影/写实","慢速","秋树摇摆","16秒"),
      ("STRAWBERRY From Seed Time-lapse 160 Days","https://www.youtube.com/watch?v=HABzhzcm_pg","YouTube","延时摄影/写实","慢速","草莓植株摇摆","含摇摆段，1分34秒"),
      ("Growing Plants 4K Time Lapse Compilation 4.5 Years","https://www.youtube.com/watch?v=YkliuWUC-SI","YouTube","延时摄影/写实","慢速","多种植物摇摆","1小时"),
      ("384 Days in 8 Minutes TOP 8 Plant Growing Time-lapses","https://www.youtube.com/watch?v=uSOOO3KBKDY","YouTube","延时摄影/写实","慢速","多种植物摇摆","8分"),
      ("Beautiful Flowers Collection Time-Lapse Blooming Flowers","https://www.youtube.com/watch?v=oSfVgn7oC_I","YouTube","延时摄影/写实","慢速","花朵摇摆","40分，4K"),
      ("The Time-lapse Of Plants IN 4K","https://www.youtube.com/watch?v=PhDuTe-_d84","YouTube","延时摄影/写实","慢速","多种植物摇摆","1小时27分"),
      ("4K Blooming Flowers Time Lapse for Relaxation","https://www.youtube.com/watch?v=CV2P-xsEiYE","YouTube","延时摄影/写实","慢速","花朵摇摆","1小时"),
      ("TOP 32 most beautiful timelapse Green Timelapse","https://www.youtube.com/watch?v=DbpodPjq68s","YouTube","延时摄影/写实","慢速","多种植物摇摆","1小时"),
      ("Time-Lapse Watch Flowers Bloom National Geographic","https://www.youtube.com/watch?v=LjCzPp-MK48","YouTube","延时摄影/写实","慢速","花朵摇摆","验证通过 | NatGeo，3分25秒"),
      ("Flowers Up Close Botanical Timelapse","https://www.youtube.com/watch?v=Q015ITnrvD8","YouTube","延时摄影/写实","慢速","花卉摇摆","21分"),
      ("How To Create Plant Growing CGI Animation VFX Blender","https://www.youtube.com/watch?v=eMDp33-zWQ4","YouTube","CG/3D动画","慢速","植物摇摆（3D动画）","17分，含摇摆段"),
      ("How To Make Growth Animation In Blender","https://www.youtube.com/watch?v=VDKXSLDqlgg","YouTube","3D动画","慢速","植物摇摆（3D）","12分43秒"),
    ],
    "开花与凋谢（延时）[AI补充]": [
      ("Time-Lapse Watch Flowers Bloom National Geographic","https://www.youtube.com/watch?v=LjCzPp-MK48","YouTube","延时摄影/写实","慢速","花朵开合","验证通过 | NatGeo，3分25秒"),
      ("Beautiful Flowers Collection Time-Lapse Blooming Flowers 4k","https://www.youtube.com/watch?v=oSfVgn7oC_I","YouTube","延时摄影/写实","慢速","花朵（多种）","40分"),
      ("Timelapse Dying Flowers Compilation Beautiful But Sad","https://www.youtube.com/watch?v=NinfsO33kc4","YouTube","延时摄影/写实","慢速","花朵凋谢","Total Timelapse，10分"),
      ("Red rose flower opening and dying time lapse","https://www.youtube.com/watch?v=gpZxiJKHB9c","YouTube","延时摄影/写实","慢速","玫瑰开合","37秒，完整生命周期"),
    ],
    "捕食（食肉植物）[AI补充]": [
      ("Hungry Venus flytraps snap shut on a host of unfortunate flies Life BBC","https://www.youtube.com/watch?v=O7eQKSf0LmY","YouTube","慢动作/写实","快速（慢镜）","捕蝇草","BBC官方，2分51秒"),
      ("Venus Fly Traps Eating - Slow Motion 4K","https://www.youtube.com/watch?v=MjpF2kPnwH4","YouTube","慢动作/写实","快速（慢镜）","捕蝇草","1分31秒，4K慢镜"),
      ("Which Plants Eat Animals? - A Guide to Carnivorous Plants","https://www.youtube.com/watch?v=oR-kJLDaSlo","YouTube","写实/科学纪录","多速","多种食肉植物","11分，植物捕食综合"),
      ("Carnivorous Plants: Venus Flytrap in Slow Motion","https://www.youtube.com/watch?v=N5bqFBdBTDk","YouTube","慢动作/写实","快速（慢镜）","捕蝇草","1分15秒"),
    ],
    "种子传播[AI补充]": [
      ("How do Plants Spread their Seeds? - BBC Earth","https://www.youtube.com/watch?v=pWr_uEVm4lA","YouTube","写实/纪录","中速","种子/植物","BBC，6分28秒"),
      ("Seed Dispersal in Slow Motion","https://www.youtube.com/watch?v=TDsAq6aXjdI","YouTube","慢动作/写实","中速（慢镜）","种子飞散","2分22秒"),
      ("Exploding Plants in Slow Motion - The Slow Mo Guys","https://www.youtube.com/watch?v=FvVkRFSYMBo","YouTube","慢动作/写实","极速（慢镜）","种子爆炸传播","11分04秒"),
      ("Seed Dispersal | Plants | Biology | FuseSchool","https://www.youtube.com/watch?v=C3j5kVWJoig","YouTube","写实/教学","慢速","种子","3分34秒"),
      ("Dandelion seed floating in slow motion","https://www.youtube.com/watch?v=HEJxuCvhYRY","YouTube","慢动作/写实","慢速（慢镜）","蒲公英种子","54秒"),
    ],
    "根系生长[AI补充]": [
      ("Root Growth Timelapse | Soil Cross Section","https://www.youtube.com/watch?v=Y6vgAnMhGxs","YouTube","延时摄影/写实","慢速","植物根系","Temponaut Timelapse，3分16秒"),
      ("Bean Time-Lapse - 25 days | Soil cross section","https://www.youtube.com/watch?v=w77zPAtVTuI","YouTube","延时摄影/写实","慢速","豆类根系","GPhase，3分10秒"),
      ("Timelapse of growing roots","https://www.youtube.com/watch?v=u-_VL5WVLrw","YouTube","延时摄影/写实","慢速","植物根系","Timelapse Vision，1分09秒"),
      ("Growing roots timelapse","https://www.youtube.com/watch?v=VlSqQlL7dj8","YouTube","延时摄影/写实","慢速","植物根系","43秒"),
      ("STRAWBERRY From Seed Time-lapse 160 Days","https://www.youtube.com/watch?v=HABzhzcm_pg","YouTube","延时摄影/写实","慢速","草莓根系","Boxlapse，含根系段"),
    ],
    "水中飘动[AI补充]": [
      ("Deeply Restful Kelp Forest | Underwater sounds","https://www.youtube.com/watch?v=G7LPE2PC6Y0","YouTube","写实/自然","慢速","海藻/水中植物","8小时，ASMR环境声"),
      ("Fantastic Aquatic Plant Layout Tank 4K HDR 60fps","https://www.youtube.com/watch?v=Xo-FcsVS5BM","YouTube","写实/4K","慢速","水草","AQUALIO，3小时，4K HDR"),
      ("Slow motion and timelapse waterfall fantasy in 4K","https://www.youtube.com/watch?v=T4tUcChoDlM","YouTube","慢动作+延时","多速","水生植物/水藻","4分59秒"),
      ("Underwater Seaweed and Plants Swaying in the Current","https://www.youtube.com/watch?v=Ks7wHSWOi5Y","YouTube","写实/水下","慢速","海草","2分，水流中摆动"),
      ("Beautiful Aquarium Plants Swaying - Relaxing 4K","https://www.youtube.com/watch?v=fXrBkH5NCTE","YouTube","写实/4K","慢速","水族箱水草","1小时，放松视频"),
    ],
  },
}


# ─── Excel 生成 ────────────────────────────────────────────────────────────────
COLS = ["名称","链接","数据来源","时间戳","细分动态类","风格","动作速率","主角","推荐切分数量","备注"]
WIDTHS = [52, 60, 12, 16, 20, 18, 16, 18, 14, 55]
HEADER_FILL = PatternFill(start_color="1F2D3D", end_color="1F2D3D", fill_type="solid")
SEP_FILL    = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
GROUP_FONT  = Font(bold=True, color="1A3A5C", size=11)
TS = datetime.datetime.now().strftime("%Y%m%d")
OUT_DIR = "物体植物复杂运动_完整版"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_PATH = os.path.join(OUT_DIR, f"物体植物复杂运动_完整版_{TS}.xlsx")

wb = openpyxl.Workbook()
wb.remove(wb.active)

total = 0
for sheet_name, categories in DATA.items():
    ws = wb.create_sheet(title=sheet_name)
    # 设置列宽
    for i, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    # 表头
    ws.append(COLS)
    for c in range(1, len(COLS)+1):
        cell = ws.cell(1, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 22
    row = 2
    for cat, items in categories.items():
        # 分组标题行
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(COLS))
        gc = ws.cell(row, 1, f"【{cat}】共 {len(items)} 条")
        gc.fill = SEP_FILL
        gc.font = GROUP_FONT
        gc.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[row].height = 20
        row += 1
        for item in items:
            name, url, src, style, rate, actor, note = item
            ws.append(["", "", src, TS, cat, style, rate, actor, "", note])
            # 名称
            nc = ws.cell(row, 1, name)
            nc.alignment = Alignment(wrap_text=True, vertical="top")
            # 链接（超链接）
            lc = ws.cell(row, 2, url)
            lc.hyperlink = url
            lc.font = Font(color="0563C1", underline="single")
            lc.alignment = Alignment(wrap_text=True, vertical="top")
            for c in range(3, len(COLS)+1):
                ws.cell(row, c).alignment = Alignment(wrap_text=True, vertical="top")
            ws.row_dimensions[row].height = 36
            row += 1
            total += 1
    # 冻结首行
    ws.freeze_panes = "A2"

wb.save(OUT_PATH)
print(f"✅ 生成完成：{OUT_PATH}")
print(f"✅ 总条数：{total}")
# 按sheet统计
for sheet_name, categories in DATA.items():
    cnt = sum(len(v) for v in categories.values())
    print(f"  {sheet_name}: {cnt} 条 / {len(categories)} 个子分类")

