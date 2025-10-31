import * as React from 'react';
import styles from './PowerAppsVersion2.module.scss';
import type { IPowerAppsVersion2Props } from './IPowerAppsVersion2Props';
//import { escape } from '@microsoft/sp-lodash-subset';


import Service from './Service';
import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import {PrimaryButton } from 'office-ui-fabric-react/lib/Button';
import {IChoiceGroupOption,ChoiceGroup,Stack,IStackStyles} from 'office-ui-fabric-react'; 
import {Icon} from 'office-ui-fabric-react/lib/Icon';
//import { sp } from '@pnp/sp';
//const sectionStackTokens: IStackTokens = { childrenGap: 10 };
const stackTokens = { childrenGap: 50 };
const stackStyles: Partial<IStackStyles> = { root: { padding: 10} };
const stackButtonStyles: Partial<IStackStyles> = { root: { width: 20 } };

const NatureofCompensation: IChoiceGroupOption[] = 

[ { key: "Yes", text: "Yes" },
  { key: "No", text: "No" }];
 let defaultUsers:string[]=[];
let ThirdBussinesowner='';
let myFinalSystemOwner='';

export interface PowerAppsDetals2{
 
  PowerApps:any,
  BusinessPurpose:any;
  PowerAppAudience:any,
  SupportingDocumenation:any,
  selectedUsers: any[];
  Ownersigs:any,
  arragment:any;
  arrangmenttext:any;
  flag:any,
  FileValue:any;
  disableFileUpload:boolean;
  AttachmentFiles:any;
  SystemownerEmailArray:any;
   SystemorTechownerpp:any;
  

}




export default class PowerAppsVersion2 extends React.Component<IPowerAppsVersion2Props,PowerAppsDetals2> {

  public _service: any;
  public GlobalService: any;
  protected ppl:any;

 public constructor(props:IPowerAppsVersion2Props){

    super(props);

    this.state={

   PowerApps:null,
  BusinessPurpose:null,
  PowerAppAudience:null,
  SupportingDocumenation:null,
      Ownersigs:[],
      arragment:null,
      arrangmenttext:null,
      selectedUsers: [],
     flag:null,
      FileValue:[],
      disableFileUpload:false,
      AttachmentFiles:[],
      SystemownerEmailArray:[],
      SystemorTechownerpp:[]


      };

      this._service = new Service(this.props.url, this.props.context);

    this.GlobalService = new Service(this.props.url, this.props.context);
 }

 public ChangeArrangment(ev: React.FormEvent<HTMLInputElement>, option: any): void {  

    this.setState({  

      arragment: option.key  

            
      });  


      this.setState({  

        arrangmenttext: option.text  

      
  
        });  

      }
  

private changeBusinessPurpose(data: any): void {

    this.setState({ BusinessPurpose: data.target.value });

  }

  private changePowerAppAudience(data: any): void {

    this.setState({ PowerAppAudience: data.target.value });

  }
  private changeSupportingDocumenation(data: any): void {

    this.setState({ SupportingDocumenation: data.target.value });

  }

   private changeFileupload(data: any) {

        let LocalFileVal= this.state.FileValue;
        
         LocalFileVal.push(data.target.files[0]);
        
        
        this.setState({FileValue:LocalFileVal});
  
        //Attachmentcount=this.state.FileValue.length;
        
        if(this.state.FileValue.length>4)
        {
        this.setState({disableFileUpload:true});
        
        }
        
        
        }
        
        private _removeItemFromDetail(Item: any) {
          console.log("itemId: " + Item.name); 
        
         let localFileValues=[];
        
         localFileValues=this.state.FileValue;
        
         if(localFileValues.length==1)
         {
        
          localFileValues=[];
         }
        
        
          for(var count=0;count<localFileValues.length;count++)
          {
        
            if(localFileValues[count].name==Item.name)
              {
                let Index=count;
        
                localFileValues.splice(Index,count);
        
              }
        
          }
        
          this.setState({FileValue:localFileValues,disableFileUpload:false});
        
        
        }

        
private async _getPeoplePickerItemsSystTechicalOwner(items: any[]) {

  defaultUsers=[];

  let First='';
  let Second='';
  

  for(var count=0;count<items.length;count++)
  {


      let userInfo1 = await this._service.getUserByLogin(items[count].loginName).then((info:any)=>{
      defaultUsers.push(info.Id);
      //BussinesOwnertext.push(info.Email);
      if(items[0]!=null)
      {

        First=items[0].secondaryText;

      }

      if(items[1]!=null)

        {
          Second=items[1].secondaryText;


        }
      
      
      ThirdBussinesowner=First+","+Second;
      myFinalSystemOwner= ThirdBussinesowner.replace(/,(\s+)?$/, '');
      
      //console.log(info);
      console.log(userInfo1);
      console.log(ThirdBussinesowner);
      console.log(myFinalSystemOwner);

 });

 
  }

  console.log(defaultUsers);

  this.setState({SystemownerEmailArray:defaultUsers});











}

// private async _getPeoplePickerItemsSystTechicalOwner1(items: any[]) {
//   const userIds: number[] = [];
//   const userNames: string[] = [];

//   for (const person of items) {
//     const info = await this._service.getUserByLogin(person.loginName);
//     userIds.push(info.Id);
//     userNames.push(person.secondaryText);
//   }

//   const joinedNames = userNames.join(", ");
//   this.setState({
//     SystemownerEmailArray: userIds,
//     SystemorTechownerpp: joinedNames
//   });

//   console.log("IDs:", userIds);
//   console.log("Names:", joinedNames);
// }



    private OnBtnClick() :void {


          if(this.state.BusinessPurpose==null || this.state.BusinessPurpose=='')
            {
              alert('Please enter BusinessPurpose');
              this.setState({ flag: false });
            }
let myfiles=[];

    for(var count=0;count<this.state.FileValue.length;count++)
    {
      
      myfiles.push(this.state.FileValue[count]);
    }


  
    this._service.EMPdetails(
      myFinalSystemOwner,
      this.state.BusinessPurpose,
      this.state.arrangmenttext,
      this.state.PowerAppAudience,
      this.state.SupportingDocumenation,
      myfiles).then(function (data:any)
  {


    alert('Record submitted successfully');

   // window.location.replace(RedirectUrl);
  

  });

          }



    public render(): React.ReactElement<IPowerAppsVersion2Props> {

    return (
  
   <Stack tokens={stackTokens} styles={stackStyles} >
<Stack>

 <b><label className={styles.labelsFonts}>1. Who is the owner(s) of this PowerApp? </label></b><br/>
  <div className={styles.myPepboxsize}>

      <PeoplePicker 
                  context={this.props.context}
                  personSelectionLimit={2}
                  showtooltip={true}
                  required={true}
                  disabled={false}
                  onChange={this._getPeoplePickerItemsSystTechicalOwner.bind(this)}
                  webAbsoluteUrl='https://capcoinc.sharepoint.com/sites/CapcoSoftwareCatalogue/'
                  showHiddenInUI={false}
                  principalTypes={[PrincipalType.User]}
                  defaultSelectedUsers={(this.state.SystemorTechownerpp && this.state.SystemorTechownerpp.length) ? [this.state.SystemorTechownerpp] : []}
                  resolveDelay={1000} />  
      
  </div>

  <b><label className={styles.labelsFonts}> 2. What is the business purpose of this app?</label><label className={styles.redcolr}>*</label></b><br/>  
  <textarea id="txtreabusiness" value={this.state.BusinessPurpose} onChange={this.changeBusinessPurpose.bind(this)} className={styles.textAreacss}></textarea><br></br>


 <b><label className={styles.labelsFonts}> 3. Is the app still actively used?</label><label className={styles.redcolr}>*</label></b><br/>  
  <b><ChoiceGroup className={styles.labelsFonts}  id="rdbarragment"  name="Teaming Arrangement" options={NatureofCompensation}   onChange={this.ChangeArrangment.bind(this)}  selectedKey={this.state.arragment}/></b><br></br>
 
   <b><label className={styles.labelsFonts}> 4. Which teams or users currently use this app</label><label className={styles.redcolr}>*</label></b><br/>  
  <textarea id="txtreaAudience" value={this.state.PowerAppAudience} onChange={this.changePowerAppAudience.bind(this)} className={styles.textAreacss}></textarea><br></br>
     
<b><label className={styles.labelsFonts}> 4. Is there a documented specification, support, or maintenance plan for this app?</label><label className={styles.redcolr}>*</label></b><br/>  
<textarea id="txtreaAudience" value={this.state.SupportingDocumenation} onChange={this.changeSupportingDocumenation.bind(this)} className={styles.textAreacss}></textarea><br></br>

 <b><label className={styles.labelsFonts}>5. Documentation</label></b><br/>
 <div> 
  <input id="infringementFiles" type="file"  name="files[]"  onChange={this.changeFileupload.bind(this)} disabled={this.state.disableFileUpload}/>

{this.state.FileValue.map((item:any,index:any) =>(

<div className={styles.padcss}>  

{item.name} <Icon iconName='Delete'  onClick={(event) => {this._removeItemFromDetail(item)}}/>
</div>

))}

</div>  <br/>
  
  <b><label className={styles.labelsFonts}>*A maximum of three files may be uploaded</label></b><br/>
  <br></br>
  <div>  
<PrimaryButton text="Submit" onClick={this.OnBtnClick.bind(this)} styles={stackButtonStyles} className={styles.Mybutton}/>
</div>
</Stack>
</Stack>

    );
  
}
}