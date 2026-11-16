import hashlib
import json
import os
import shutil
from pathlib import Path
from zipfile import ZipFile

OUT=Path(__file__).parent
MASTER=Path('/Users/cc/Desktop/圣诞总表.xlsx')
FOLDER=Path('/Users/cc/Desktop/二店圣诞铺货_只上传这三份')
OLD_UPLOAD=FOLDER/'二店_圣诞圆桌布09-11_上传.xlsm'
NEW_UPLOAD=FOLDER/'二店_圣诞桌布09-11及25-26_上传.xlsm'
NAME='二店_圣诞桌布09-11及25-26单链接V6.xlsm'

def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def verified_replace(source,target):
    temp=target.with_name(target.name+'.pending')
    shutil.copy2(source,temp)
    assert sha(temp)==sha(source)
    with ZipFile(temp) as workbook:
        assert workbook.testzip() is None
    os.replace(temp,target)

def main():
    integration=json.loads((OUT/'integration_audit.json').read_text())
    master_audit=json.loads((OUT/'master_append_audit.json').read_text())
    template_audit=json.loads((OUT/'v6_validation_and_pricing.json').read_text())
    archive=Path(integration['backup'])
    assert sha(MASTER)==master_audit['source_sha256'], 'Desktop master changed while preparing append.'
    assert sha(OUT/'圣诞总表.xlsx')==master_audit['output_sha256']
    assert sha(OUT/NAME)==template_audit['sha256']
    assert not template_audit['validation_findings']
    assert template_audit['skus']==['CA-SD-09','CA-SD-10','CA-SD-11','CA-SD-25','CA-SD-26']
    archive.mkdir(parents=True,exist_ok=True)
    shutil.copy2(MASTER,archive/MASTER.name)
    if OLD_UPLOAD.exists():
        shutil.copy2(OLD_UPLOAD,archive/OLD_UPLOAD.name)
    FOLDER.mkdir(parents=True,exist_ok=True)
    if NEW_UPLOAD.exists():
        shutil.copy2(NEW_UPLOAD,archive/NEW_UPLOAD.name)
    verified_replace(OUT/'圣诞总表.xlsx',MASTER)
    verified_replace(OUT/NAME,NEW_UPLOAD)
    if OLD_UPLOAD.exists():
        assert sha(OLD_UPLOAD)==sha(archive/OLD_UPLOAD.name)
        OLD_UPLOAD.unlink()
    assert sha(MASTER)==master_audit['output_sha256']
    assert sha(NEW_UPLOAD)==template_audit['sha256']
    result={'master':str(MASTER),'upload':str(NEW_UPLOAD),'archive':str(archive),
            'old_round_upload_archived':not OLD_UPLOAD.exists(),
            'template_skus':template_audit['skus'],'master_cady_rows':32,
            'master_sha256':sha(MASTER),'upload_sha256':sha(NEW_UPLOAD)}
    (OUT/'desktop_delivery.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
    print(json.dumps(result,ensure_ascii=False))

if __name__=='__main__':
    main()
