import * as React from 'react';
import styles from './SharePageWeb.module.scss';
import { ISharePageWebProps } from './ISharePageWebProps';
import { escape } from '@microsoft/sp-lodash-subset';
//import PnPspSendEmailUtility from './emailDialog/PnPspSendEmailUtility';
//import { IPnPspSendEmailUtilityProps } from './emailDialog/IPnPspSendEmailUtilityProps';
import { PrimaryButton, DefaultButton } from 'office-ui-fabric-react/lib/Button';
import { Dialog, DialogType, DialogFooter } from 'office-ui-fabric-react/lib/Dialog';
import "@pnp/sp/webs";
import { sp } from "@pnp/sp";
import "@pnp/sp/sputilities";
import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { RichText } from "@pnp/spfx-controls-react/lib/RichText";
import { Label } from 'office-ui-fabric-react/lib/Label';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { htmlElementProperties } from 'office-ui-fabric-react';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
// https://www.spguides.com/spfx-send-email/
export interface ISharePageWebStates {
  ToEmail: any;
 // CcEmail: any;
  EmailSubject: any;
  EmailBody: any;
  showDialog?: boolean;
  
}

export default class SharePageWeb extends React.Component<ISharePageWebProps,ISharePageWebStates> {
  
  constructor(props) {
    
    super(props);
    
    this.state = {
      ToEmail: [],
    //  CcEmail: [],
      EmailSubject: "NewsHub: " + document.title,
      EmailBody: "", //<a href='"+ window.location.href + "'>" +  document.title + " </a>"+"<p>"+ this.props.siteUrl+"</p>" + "<p>" +  firstPara + "</p>" + document.getElementsByClassName('CanvasComponent')[0].getElementsByTagName('img')[0],
     
      showDialog: false,
     
    };

    sp.setup({
      spfxContext: this.props.spconect,
      
    });
  }

 

  private _closeDialog() {
    this.setState({ showDialog: false });
}
private _openDialog() {
  this.setState({ showDialog: true });
}

public _getPeoplePickerItems = async (items: any[], EmailToSend) => {
  console.log('Items:', items);
  if (EmailToSend == "ToEmail") {
    if (items.length > 0) {
      let assignedarrToEmail = [];
      for (var i = 0; i < items.length; i++) {
        assignedarrToEmail.push(items[i].secondaryText);
      }
      this.setState({ ToEmail: assignedarrToEmail });
    }
    else {
      this.setState({ ToEmail: [] });
    }
  }
 /* else if (EmailToSend == "CcEmail") {
    if (items.length > 0) {
      let assignedarrCcEmail = [];
      for (var i = 0; i < items.length; i++) {
        assignedarrCcEmail.push(items[i].secondaryText);
      }
      this.setState({ CcEmail: assignedarrCcEmail });
    }
    else {
      this.setState({ CcEmail: [] });
    }
  } */
}

private onTextChange = (newText: string) => {
  this.setState({ EmailBody: newText });
  return newText;
}
private _onChange1 = (ev: React.FormEvent<HTMLInputElement>, newValue?: string) => {
  this.setState({ EmailSubject: newValue || '' });
}
private async SendAnEmil() {
  if (!this.state.ToEmail || this.state.ToEmail.length === 0) {
    alert("Please Enter Valid Email ID");
    return;
  }

  const toRecipients = (this.state.ToEmail || []).map((email: string) => ({
    emailAddress: { address: email }
  }));

  const message = {
    subject: this.state.EmailSubject,
    body: { contentType: "HTML", content: "<p>Here is a News Hub article " + this.props.context.pageContext._user.displayName + " wanted to share with you.</p>" + this.state.EmailBody },
    toRecipients: toRecipients
  };

  try {
    const factory = this.props.context.msGraphClientFactory;
    // For modern SPFx use getClient('3') if you need MSGraphClient V3; otherwise getClient() is fine
    const client = await factory.getClient();
    await client.api('/me/sendMail').post({ message });
    this.setState({ showDialog: false });
  } catch (err) {
    console.error('Graph sendMail error', err);
    alert('Error sending email: ' + (err.message || err));
  }
}
  public render(): React.ReactElement<ISharePageWebProps> { 
  
    var firstPara;
    if (document.body.querySelector('[data-automation-id="textBox"]') != null) {
      if(document.body.querySelector('[data-automation-id="textBox"]').hasChildNodes())
      {
      //firstPara = document.body.querySelector('[data-automation-id="textBox"]').getElementsByTagName('p')[0].innerHTML.slice(0,250) + "..";
      firstPara = document.body.querySelector('[data-automation-id="textBox"]').textContent.slice(0,250) + "..";
      }
    } else { firstPara = "";}
   
    var textHtml = "<a href='"+ window.location.href + "'>" +  document.title + " </a>"+ "<p>" +  firstPara + "</p>" ;
 

 
   
    return (
      
            <div id="sharePage" className={ styles.sharePageWeb }>
              
        <div className={ styles.container }>
        <div className={ styles.row }>
             
           <p >Share this story with your colleaguess</p>
              <div className={ styles.shareBut}>
              
              <div id='customShareTeamsBTN' > </div>
              <div id='emailUrl' onClick={() => this.setState({ showDialog: true, EmailBody: textHtml })} ><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2048 2048"><path d="M672 1027q0 39-9 74t-28 64-50 44-74 17q-42 0-72-17t-49-46-28-65-9-73q0-38 9-74t28-65 51-46 74-18q44 0 74 18t48 47 27 65 8 75zm1376-3v800q0 40-28 68t-68 28H608q-40 0-68-28t-28-68v-288H85q-35 0-60-25t-25-60V597q0-35 25-60t60-25h555V218q0-38 26-64t64-26h1100q38 0 64 26t26 64v708l106 61h1q9 6 15 16t6 21zm-512-704v256h256V320h-256zm0 384v256h256V704h-256zm0 384v156l260-156h-260zm-448-768v256h320V320h-320zm0 384v256h320V704h-320zm0 384v173l206 128 114-68v-233h-320zM768 320v192h171q5 0 10 1t11 3V320H768zM510 1364q77 0 137-26t101-73 62-110 22-137q0-71-21-132t-61-106-98-70-132-26q-79 0-140 25t-103 72-63 111-22 140q0 72 22 133t63 105 100 69 133 25zm130 428h1057l-673-420v79q0 35-25 60t-60 25H640v256zm1280-11v-618l-504 302 504 316z" fill="#333333"></path></svg><span> Email</span></div>
              <div id='copyUrl'><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 2048 2048"><path d="M1536 768v128q76 0 145 17t123 56 84 99 32 148q0 66-25 124t-69 101-102 69-124 26h-512q-66 0-124-25t-101-69-69-102-26-124q0-87 31-147t85-99 122-56 146-18V768h-64q-93 0-174 35t-142 96-96 142-36 175q0 93 35 174t96 142 142 96 175 36h512q93 0 174-35t142-96 96-142 36-175q0-93-35-174t-96-142-142-96-175-36h-64zm-640 512v-128q76 0 145-17t123-56 84-99 32-148q0-66-25-124t-69-101-102-69-124-26H448q-66 0-124 25t-101 69-69 102-26 124q0 87 31 147t85 99 122 56 146 18v128h-64q-93 0-174-35t-142-96-96-142T0 832q0-93 35-174t96-142 142-96 175-36h512q93 0 174 35t142 96 96 142 36 175q0 93-35 174t-96 142-142 96-175 36h-64z" fill="#333333"></path></svg>
              <span className={ styles.tooltiptext} id='myTooltip'>Copy Link</span>
              </div>
              </div>
          </div>
        </div>
        <Dialog
        isOpen={this.state.showDialog}
        type={DialogType.normal}
        onDismiss={this._closeDialog.bind(this)}
       
        isBlocking={true}
        containerClassName={'ms-dialogMainOverride '  + styles.textDialog}
    >
<h2>Email link</h2>
<form>
          <Label>To : </Label>
          <PeoplePicker
             context={this.props.context}
             titleText="People Picker"
             personSelectionLimit={3}              
             showtooltip={true}
             onChange={(Items) => this._getPeoplePickerItems(Items, "ToEmail")}
             required={true}
             disabled={false} 
             showHiddenInUI={false}
             principalTypes={[PrincipalType.User]}
             resolveDelay={1000}
          />
           <br />
          <Label>Subject : </Label>
          <TextField
            value={this.state.EmailSubject}
            onChange={this._onChange1}
            //styles={{ fieldGroup: { width: 300 } }}
          />
          <br />
          <Label>Body : </Label>
          <RichText className={styles.BdyStyle} value={this.state.EmailBody} placeholder="Body.." onChange={(txt) => this.onTextChange(txt)} />
         
          <br />
</form>

<DialogFooter>
<PrimaryButton onClick={this.SendAnEmil.bind(this)} text='Send Email' />
                        <DefaultButton onClick={this._closeDialog.bind(this)} text='Cancel' />
                    </DialogFooter>
        </Dialog>
     
      </div>
        
    ); 
   
  }
}
