from pathlib import Path
import json, base64, html as markup, re
root=Path(__file__).resolve().parent
names='郑州一组 杭州一组 广州一组 长沙一组 合肥一组 郑州三组 西安一组 广州二组 武汉二组 成都一组 武汉一组 武汉三组 佛山一组 苏州一组 郑州二组 重庆一组 深圳一组 洛阳一组 南昌一组 济南一组 成都二组 济南二组 厦门一组 温州一组 八一一组 太原一组 广佛一组 营销中心飞虎战队 厦门二组 广天一组 东莞一组 长春一组 宁波一组 上海一组 青岛一组 芜湖一组 无锡一组 贵阳一组 中州一组 南宁一组 沈阳一组 石家庄一组 南京一组 新乡一组 北京一组 霸都一组 昆明一组 杭二一组 广州雏鹰组 庐州一组 天河一组 江城一组 大连一组 蓉城一组 天津一组 星城一组 聊城一组 广天雏鹰组 大客户销售部广州 锦城一组 芙蓉一组 九江一组 杭州雏鹰组 蜀都一组 合肥雏鹰组 武汉雏鹰组 番禺一组 泉州一组 咸阳一组 成都雏鹰组 南昌雏鹰组 长沙雏鹰组 荆楚一组 郑州雏鹰组 佛山雏鹰组 未知 重庆雏鹰组 昆明雏鹰组 八一雏鹰组 深圳雏鹰组 大客户销售部南昌 东莞雏鹰组 济南雏鹰组 雄鹰战队雄鹰三部 番禺战区 大客户销售部北京 芙蓉雏鹰组 庐州战区 星城雏鹰组 芜湖雏鹰组 长春雏鹰组 蜀都雏鹰组 太原雏鹰组 天河雏鹰组 南京雏鹰组 大客户销售部深圳 广佛雏鹰组 中州雏鹰组 温州雏鹰组 天津雏鹰组 产研中心开发部 运营中心运营部'.split()
html=(root/'template.html').read_text().replace('__NAMES__',json.dumps(names,ensure_ascii=False)).replace('__CSS__',(root.parent/'prototype-components/pagination/pagination.css').read_text()).replace('__JS__',(root.parent/'prototype-components/pagination/pagination.js').read_text())
lib=(root/'xlsx-style.min.js').read_text().replace('</script','<\\/script')
html=html.replace('__EXPORT__',"const fields="+(root/'headers.json').read_text()+";\n"+(root/'export.js').read_text()).replace('<script>', '<script>'+lib+'\n</script><script>',1)
org_data=html.split('const org={',1)[1].split('};',1)[0]
excluded=re.findall(r"'([^']+)'",html.split('const selfOperatedZones=new Set([',1)[1].split(']);',1)[0])
org_data=json.dumps({area:' '.join(z for z in zones.split() if z+'战区' not in excluded) for area,zones in re.findall(r"'([^']+)':'([^']+)'",org_data)},ensure_ascii=False)
rules=base64.b64encode((root/'settlement-rules.png').read_bytes()).decode()
doc=(root/'requirements.template.html').read_text().replace('__ORG_DATA__',org_data).replace('__RULE_IMAGE__','data:image/png;base64,'+rules)
(root/'requirements.html').write_text(doc)
html=html.replace('__PRD__',markup.escape(doc,quote=True))
(root/'index.html').write_text(html)
print('Built',len(names),'departments')
