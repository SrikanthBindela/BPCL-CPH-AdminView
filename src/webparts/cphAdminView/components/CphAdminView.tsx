
import * as React from 'react';
import styles from './CphAdminView.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { IPeoplePickerContext } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import CreateUser from "./CreateUser";
import { IPersonaProps } from "@fluentui/react";
import "bootstrap-icons/font/bootstrap-icons.css";
import ErrorService from "../../../Services/ErrorService";
import {
  Row,
  Col,
  Form,
  Button,
  Table,
  Card,
  Pagination,
} from "react-bootstrap";
//import "@fontsource/inter"; 
import "@fontsource/inter/500.css";
import "@fontsource/inter/600.css";
import "@fontsource/inter/700.css";

export interface ICphAdminViewProps {
  context: WebPartContext;
}
export interface IUserPermissionRow {
  rowKey: string; 
  userId: number;
  name: string;
  email: string;
  teamName: string;
  role: string;
  news: boolean;
  events: boolean;
  broadcast: boolean;
  banner: boolean;
 
}
export interface ICphTeamCmState {
  rows: IUserPermissionRow[];
  filteredRows: IUserPermissionRow[];
  loading: boolean;
  selectedTeam: string;
  selectedRole: string;
  editRow: IUserPermissionRow | undefined;

  bulkNewsCorporate: boolean;
  bulkEventsDL: boolean;
  bulkBroadcastDL: boolean;
  bulkBrandCorp : boolean;

  currentView: "LIST" | "CREATE";
  showModal: boolean;
  modalTitle: string;
  modalMessage: string;
  modalType: "INFO" | "CONFIRM";
  onConfirm?: () => void;
  validationMessage?: string;
  teams: string[];  // to load only team exist in List
  searchText: string; // to serach textbox
  currentPage: number;
  pageSize: number;
  AllowNewsCreation: boolean;
  AllowEventCreation: boolean;
  AllowBroadcastCreation: boolean;
  AllowBrandCreation: boolean;
  allTeams: string[];
  isSiteAdmin: boolean | undefined;

}
type ISPUserLite = {
  Id: number;
  Title: string;
  EMail: string;
};

type ITeamCMItemLite = {
   Id?: number;
  TeamName?: { TeamName: string };
  NewsCreators?: ISPUserLite[];
  EventCreators?: ISPUserLite[];
  BroadcastCreators?: ISPUserLite[];
  BrandCreators?: ISPUserLite[];
  PrimaryContentManager?: ISPUserLite[];
  Approvers?: ISPUserLite[];
   
  IsNewsCreator?: boolean;
  IsEventCreator?: boolean;
  IsBroadcastCreator?: boolean;
  IsBrandCreator?: boolean;

  IsCorpNewsCreator?: boolean;
  IsDLBroadcastCreator?: boolean;
  IsDLEventCreator?: boolean;
  IsCorpBrandCreator?: boolean;
};
  
export default class CphAdminView extends React.Component<ICphAdminViewProps, ICphTeamCmState> {

  constructor(props: ICphAdminViewProps) {
    super(props);
    this.state = {
      rows: [],
      filteredRows: [],
      loading: true,
      selectedTeam: '',
      selectedRole: '',
      editRow: undefined,
      // new bulk states
      bulkNewsCorporate: false,
      bulkEventsDL: false,
      bulkBroadcastDL: false,
      bulkBrandCorp: false,
      currentView: "LIST",
      showModal: false,
      modalTitle: "",
      modalMessage: "",
       modalType: "INFO",
      validationMessage: "",
      teams: [],
      searchText: '',
      currentPage: 1,
      pageSize: 10,
      AllowNewsCreation: false,
      AllowEventCreation: false,
      AllowBroadcastCreation: false,
      AllowBrandCreation: false,
      allTeams: [],
      isSiteAdmin: undefined
      
    };
  }

 private async checkIfSiteAdmin(): Promise<boolean> {
  try {
    const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/currentuser?$select=IsSiteAdmin`;

    const res = await fetch(url, {
      headers: { Accept: "application/json;odata=nometadata" }
    });

    const data = await res.json();
    return data.IsSiteAdmin === true;

  } catch (error) {
      ErrorService.logError("checkIfSiteAdmin", error);
      this.showMessage(
        "Error",
        ErrorService.getUserMessage(error)
      );
    return false;
  }
}
  
  public async componentDidMount(): Promise<void> {

      const isAdmin = await this.checkIfSiteAdmin();
      console.log("Is user is admin: ", isAdmin);
      if (!isAdmin) 
      {
        window.location.href =this.props.context.pageContext.web.absoluteUrl + "/_layouts/15/AccessDenied.aspx";
       // this.setState({ isSiteAdmin: false, loading: false });
        return; //  STOP further execution
      }

      this.setState({ isSiteAdmin: true });
      await this.loadTeamCMData();
    }

  private showMessage = (
        title: string,
        message: string,
        type: "INFO" | "CONFIRM" = "INFO",
        onConfirm?: () => void
      ): void => {
        this.setState({
          showModal: true,
          modalTitle: title,
          modalMessage: message,
          modalType: type,
          onConfirm
        });
      };

  private getPeoplePickerContext(): IPeoplePickerContext {
    return {
      absoluteUrl: this.props.context.pageContext.web.absoluteUrl,
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      spHttpClient: this.props.context.spHttpClient as any,
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      msGraphClientFactory: this.props.context.msGraphClientFactory as any
    };
  }

  // private async getRequestDigest(): Promise<string> 
  // {
  //   const res = await fetch(`${this.props.context.pageContext.web.absoluteUrl}/_api/contextinfo`, {
  //     method: "POST",
  //     headers: { "Accept": "application/json;odata=nometadata" }
  //   });

  //   if (!res.ok) {
  //     throw { status: res.status };
  //   }
  //   const data = await res.json();
  //   return data.FormDigestValue;
  // }
  private async getRequestDigest(): Promise<string> {
  try {
    const res = await fetch(
      `${this.props.context.pageContext.web.absoluteUrl}/_api/contextinfo`,
      {
        method: "POST",
        headers: {
          "Accept": "application/json;odata=nometadata"
        }
      }
    );

    if (!res.ok) {
      throw new Error(`HTTP Error: ${res.status}`);
    }

    const data = await res.json();
    return data.FormDigestValue;

  } catch (error) {
    ErrorService.logError("getRequestDigest", error);
    throw error;
  }
}

 private async getTeamItem(teamName: string): Promise<ITeamCMItemLite> {
    const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('TeamCMList')/items?$filter=TeamName/TeamName eq '${teamName}'&$select=Id,NewsCreators/Id,EventCreators/Id,BroadcastCreators/Id,BrandCreators/Id,PrimaryContentManager/Id,Approvers/Id,IsCorpNewsCreator,
IsDLBroadcastCreator,IsDLEventCreator,IsCorpBrandCreator,IsNewsCreator,IsEventCreator,IsBroadcastCreator,IsBrandCreator&$expand=NewsCreators,EventCreators,BroadcastCreators,BrandCreators,PrimaryContentManager,Approvers`;
    const res = await fetch(url, { headers: { Accept: 'application/json;odata=nometadata' } });
    const data = await res.json();
    return data.value[0] as ITeamCMItemLite;// one item per team
  }

  // ============== ADD NEW ROW code =================
  private addNewRow = (): void => {
      //  Prevent multiple new rows
    if (this.state.editRow?.rowKey.startsWith("NEW_")) {
        return;
      }
    const blankRow: IUserPermissionRow = {
      rowKey: "NEW_" + Date.now(),
      userId: 0,
      name: "",
      email: "",
      teamName: this.state.selectedTeam || "",
      role: "Content Creator",
      news: false,
      events: false,
      broadcast: false,
      banner: false,
      // goverance:false,
      // Report: false,
    };
      this.setState((prev) => ({
          rows: [blankRow, ...prev.rows],
          filteredRows: [blankRow, ...prev.filteredRows],
          editRow: blankRow,
          currentPage: 1 
        }));

  };

  // ================= LOAD DATA =================

private async loadTeamCMData(): Promise<void> {
try{
  const url: string =
    this.props.context.pageContext.web.absoluteUrl +
    "/_api/web/lists/getbytitle('TeamCMList')/items" +
    "?$select=Id," +
    "TeamName/TeamName," +
    "PrimaryContentManager/Id,PrimaryContentManager/Title," +
    "Approvers/Id,Approvers/Title," +
    "NewsCreators/Id,NewsCreators/Title," +
    "EventCreators/Id,EventCreators/Title," +
    "BroadcastCreators/Id,BroadcastCreators/Title," +
    "BrandCreators/Id,BrandCreators/Title," +
    "IsCorpNewsCreator,IsDLBroadcastCreator,IsDLEventCreator,IsCorpBrandCreator," +
    "IsNewsCreator,IsEventCreator,IsBroadcastCreator,IsBrandCreator" +
    "&$expand=TeamName,PrimaryContentManager,Approvers,NewsCreators,EventCreators,BroadcastCreators,BrandCreators";

  const response: Response = await fetch(url, {
    headers: { Accept: "application/json;odata=nometadata" }
  });

  const data: { value: ITeamCMItemLite[] } = await response.json();

  /* -----------------------------
      TEAM DROPDOWN SOURCE
  ------------------------------*/

  const teams: string[] = Array.from(
    new Set<string>(
       data.value.map((item: ITeamCMItemLite) => item.TeamName?.TeamName || "")
        .filter((t: string) => t !== "")
    )
  );

  /* -----------------------------
     BULK FLAG BINDING
  ------------------------------*/

  if (data.value.length > 0) {
    const firstItem = data.value[0];

    this.setState({
      bulkNewsCorporate: firstItem.IsCorpNewsCreator === true,
      bulkEventsDL: firstItem.IsDLEventCreator === true,
      bulkBroadcastDL: firstItem.IsDLBroadcastCreator === true,
      bulkBrandCorp: firstItem.IsCorpBrandCreator === true,
      AllowNewsCreation: firstItem.IsNewsCreator === true,
      AllowEventCreation: firstItem.IsEventCreator === true,
      AllowBroadcastCreation: firstItem.IsBroadcastCreator === true,
      AllowBrandCreation: firstItem.IsBrandCreator === true
    });
  }

  /* -----------------------------
     ROW BUILDING LOGIC 
  ------------------------------*/

  const rows: IUserPermissionRow[] = [];

  const getRow = (
    user: ISPUserLite,
    teamName: string,
    role: string,
    item?: ITeamCMItemLite
  ): IUserPermissionRow => {

    const rowKey = teamName + "_" + user.Id + "_" + role;
    const existing = rows.find(r => r.rowKey === rowKey);
    if (existing) return existing;

    const row: IUserPermissionRow = {
      rowKey,
      userId: user.Id,
      name: user.Title,
      email: user.EMail,
      teamName,
      role,
      news: false,
      events: false,
      broadcast: false,
      banner: false
    };

    if (role === "Content Manager" || role === "Content Approver") {
      row.news = item?.IsNewsCreator === true;
      row.events = item?.IsEventCreator === true;
      row.broadcast = item?.IsBroadcastCreator === true;
      row.banner = item?.IsBrandCreator === true;
    }
    rows.push(row);
    return row;
  };

    for (const item of data.value) {
      const teamName: string = item.TeamName?.TeamName || "";

        item.PrimaryContentManager?.forEach(u => {
          getRow(u, teamName, "Content Manager", item);
        });

        item.Approvers?.forEach(u => {
          getRow(u, teamName, "Content Approver", item);
        });

        item.NewsCreators?.forEach(u => {
          getRow(u, teamName, "Content Creator").news = true;
        });

        item.EventCreators?.forEach(u => {
          getRow(u, teamName, "Content Creator").events = true;
        });

        item.BroadcastCreators?.forEach(u => {
          getRow(u, teamName, "Content Creator").broadcast = true;
        });

        item.BrandCreators?.forEach(u => {
          getRow(u, teamName, "Content Creator").banner = true;
        });
    }
      /* -----------------------------
        KEEP SELECTED TEAM
      ------------------------------*/

      const currentSelectedTeam = this.state.selectedTeam;
      let teamToUse = currentSelectedTeam;
      if (!teamToUse) {
        teamToUse = teams.length > 0 ? teams[0] : "";
      }
      const filtered = rows.filter(r => r.teamName === teamToUse);

      /* -----------------------------
        FINAL STATE SET
      ------------------------------*/

      this.setState({
        rows,
        filteredRows: filtered,
        teams,              
        selectedTeam: teamToUse,
        loading: false
      });
    }
    catch (error) {

     ErrorService.logError("loadTeamCMData", error);

     this.showMessage(
        "Error",
        ErrorService.getUserMessage(error)
     );

     this.setState({ loading: false });
  }
}

private async onFilterChange(team: string, role: string): Promise<void> {

  const filtered = this.state.rows.filter(r =>
    (team === '' || r.teamName === team) &&
    (role === '' || r.role === role)
  );

  this.setState({
    selectedTeam: team,
    selectedRole: role,
    filteredRows: filtered,
    currentPage: 1
  });

  if (team) {
    const teamItem = await this.getTeamItem(team);

    if (teamItem) {
      this.setState({
        bulkNewsCorporate: teamItem.IsCorpNewsCreator === true,
        bulkEventsDL: teamItem.IsDLEventCreator === true,
        bulkBroadcastDL: teamItem.IsDLBroadcastCreator === true,
        bulkBrandCorp: teamItem.IsCorpBrandCreator === true,
        AllowNewsCreation: teamItem.IsNewsCreator === true,
        AllowEventCreation: teamItem.IsEventCreator === true,
        AllowBroadcastCreation: teamItem.IsBroadcastCreator === true,
        AllowBrandCreation: teamItem.IsBrandCreator === true
      });
    }
  }
}

  // ================= EDIT =================
  private startEdit = (row: IUserPermissionRow): void => { this.setState({ editRow: { ...row } }); };
  
  private cancelEdit = (): void => {
    console.log("Cancel clicked");
    const editRow = this.state.editRow;

    if (editRow && editRow.rowKey.startsWith("NEW_")) {
      this.setState(prev => ({
        rows: prev.rows.filter(r => r.rowKey !== editRow.rowKey),
        filteredRows: prev.filteredRows.filter(r => r.rowKey !== editRow.rowKey),
        editRow: undefined,
        validationMessage: ""   // clear error
      }));
    } else {
      this.setState({
        editRow: undefined,
        validationMessage: ""   // clear error
      });
    }
  };

  private onEditChange = (field: keyof IUserPermissionRow, value: unknown): void =>{

  this.setState(prev => {
    const updated = {
      ...(prev.editRow as IUserPermissionRow),
      [field]: value
    };

    //  When role changes to Manager or Approver
    if (field === "role" && (value === "Content Manager" || value === "Content Approver") ) 
      {
      updated.news = this.state.AllowNewsCreation;     // AllowNewsCreation
      updated.events = this.state.AllowEventCreation;        // AllowEventCreation
      updated.broadcast = this.state.AllowBroadcastCreation;  // AllowBroadcastCreation
      updated.banner = this.state.AllowBrandCreation;       // AllowBrandCreation
    }
   
    //  If switching BACK to Creator → reset permissions
    if (field === "role" && value === "Content Creator") {
      updated.news = false;
      updated.events = false;
      updated.broadcast = false;
      updated.banner = false;
    }

    return { editRow: updated };
  });
};
    // this code for dulpicate validation
  // private onPeoplePickerChange = (items: IPersonaProps[]): void => {
  //   if (!items || items.length === 0) {
  //     this.setState({ validationMessage: "" });
  //     return;
  //   }

  //   const user = items[0];
  //   const userId = user.id ? parseInt(user.id.toString(), 10) : 0;

  //   //  Duplicate check
  //   if (this.isUserAlreadyExists(userId)) {
  //     this.setState(prev => ({
  //       editRow: {
  //         ...(prev.editRow as IUserPermissionRow),
  //         userId: 0,
  //         name: "",
  //         email: ""
  //       },
  //       validationMessage: "User already exists for the selected team"
  //     }));
  //     return;
  //   }

  //   // ✅ Valid user
  //   this.setState(prev => ({
  //     editRow: {
  //       ...(prev.editRow as IUserPermissionRow),
  //       userId,
  //       name: user.text || "",
  //       email: user.secondaryText || ""
  //     },
  //     validationMessage: ""
  //   }));
  // };
  // this without duplicate validation
  
  // code is for people picker change with no validation
  
  private onPeoplePickerChange = (items: IPersonaProps[]): void => {
  if (!items || items.length === 0) {
    this.setState({ validationMessage: "" });
    return;
  }

  const user = items[0];
  const userId = user.id ? parseInt(user.id.toString(), 10) : 0;

  this.setState(prev => ({
    editRow: {
      ...(prev.editRow as IUserPermissionRow),
      userId,
      name: user.text || "",
      email: user.secondaryText || ""
    },
    validationMessage: ""   // clear any previous message
  }));
};


  private isNewRow = (): boolean => {
  return !!this.state.editRow && this.state.editRow.rowKey.startsWith("NEW_");
};

  // ================= SAVE EDIT =================

  private saveEdit = async (): Promise<void> => {

        const edited = this.state.editRow;
          if (!edited) return;

          // HARD STOP — no REST call, no success message
          if (!this.isEditRowValid()) {
            return;
          }

  try {
    // 1️⃣ Get SharePoint item for the team
    const teamItem = await this.getTeamItem(edited.teamName);
    if (!teamItem) {
      alert("Team item not found");
      this.showMessage("Error", "Team item not found.");
      return;
    }

    // 2️⃣ Prepare payload
     // eslint-disable-next-line @typescript-eslint/no-explicit-any
    //const payload: any = { __metadata: { type: "SP.Data.TeamCMListListItem" } };

    const payload: Record<string, unknown> = {
  __metadata: { type: "SP.Data.TeamCMListListItem" }
};
   
     // Only update creator columns if role is Content Creator

      if (edited.role === "Content Creator") {
          const map: Record<string, string> = {
            news: "NewsCreators",
            events: "EventCreators",
            broadcast: "BroadcastCreators",
            banner: "BrandCreators"
          };

          const isNewRow = edited.rowKey.startsWith("NEW_");
         
          Object.keys(map).forEach((flag) => {
              const col = map[flag];
              const currentUsers = (teamItem as Record<string, ISPUserLite[]>)[col] || [];
              let ids: number[] = currentUsers.map((u: ISPUserLite) => u.Id);

              const shouldExist = Boolean(edited[flag as keyof IUserPermissionRow]);
              const userId = edited.userId;
              const exists = ids.includes(userId);

              if (shouldExist && !exists) {
                ids.push(userId);
              }

              if (!isNewRow && !shouldExist && exists) {
                ids = ids.filter(x => x !== userId);
              }

              payload[col + "Id"] = { results: ids };
            });
        }

     //Only update role column if editing that role
        if (edited.role === "Content Manager") {
          const existingManagers = (teamItem.PrimaryContentManager || [])
            .map((u: ISPUserLite) => u.Id);

          if (!existingManagers.includes(edited.userId)) {
            payload.PrimaryContentManagerId = {
              results: [...existingManagers, edited.userId]
            };
          }
        }

        if (edited.role === "Content Approver") {
          const existingApprovers = (teamItem.Approvers || [])
            .map((u: ISPUserLite) => u.Id);

          if (!existingApprovers.includes(edited.userId)) {
            payload.ApproversId = {
              results: [...existingApprovers, edited.userId]
            };
          }
        }

        if (edited.role === "Content Manager" || edited.role === "Content Approver") 
          {
            payload.IsNewsCreator = edited.news === true;
            payload.IsEventCreator = edited.events === true;
            payload.IsBroadcastCreator = edited.broadcast === true;
            payload.IsBrandCreator = edited.banner === true;
          }

    // 4️⃣ REST update
    const digest = await this.getRequestDigest();
    const updateUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('TeamCMList')/items(${teamItem.Id})`;

    const res = await fetch(updateUrl, {
      method: "POST",
      headers: {
        "Accept": "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": digest,
        "IF-MATCH": "*",
        "X-HTTP-Method": "MERGE"
      },
      body: JSON.stringify(payload)
    });

   if (!res.ok) {
    const errorObj = {
      status: res.status
    };
    throw errorObj;
}

    // 5️⃣ Update UI state
    const rows: IUserPermissionRow[] = this.state.rows.map(r =>
      r.userId === edited.userId && r.teamName === edited.teamName ? edited : r
    );

    let updatedRows = rows;

      //  Remove temporary NEW row if it exists
      if (edited.rowKey.startsWith("NEW_")) {
        updatedRows = rows.filter(r => r.rowKey !== edited.rowKey);
      }

      this.setState({
        rows: updatedRows,
        filteredRows: updatedRows,
        editRow: undefined
      });

    this.showMessage(
          "Success",
          "Saved Successfully ✅",
          "INFO",
          () => this.setState({ currentView: "LIST" })
        );
    // Reload latest data from SharePoint
    await this.loadTeamCMData();
   await  this.onFilterChange(edited.teamName, this.state.selectedRole);

  } catch (error) 
   {
      ErrorService.logError("saveEdit", error);
      this.showMessage(
        "Error",
        ErrorService.getUserMessage(error)
      );
   }
};


  // ================= DELETE =================

  // ✅ The actual deletion after user confirms
  private deleteUserFromTeamConfirmed = async (edited: IUserPermissionRow): Promise<void> => {
    try {
      const teamItem = await this.getTeamItem(edited.teamName);
      if (!teamItem) { 
        this.showMessage("Error", "Team item not found ❌");
        return; 
      }

      // Build payload to remove user from all roles
     const payload: Record<string, unknown> = {
        __metadata: { type: "SP.Data.TeamCMListListItem" }
      };

      // Remove based on ROLE only
        if (edited.role === "Content Manager") 
          {
            const ids = (teamItem.PrimaryContentManager || [])
           .filter((u: ISPUserLite) => u.Id !== edited.userId)
            .map((u: ISPUserLite) => u.Id);

            payload.PrimaryContentManagerId = { results: ids };
          }

        else if (edited.role === "Content Approver")
          {
             const ids = (teamItem.Approvers || [])
            .filter((u: ISPUserLite) => u.Id !== edited.userId)
            .map((u: ISPUserLite) => u.Id);

             payload.ApproversId = { results: ids };
          }

        else if (edited.role === "Content Creator") {

          if (edited.news) {
            const ids = (teamItem.NewsCreators || [])
             .filter((u: ISPUserLite) => u.Id !== edited.userId)
              .map((u: ISPUserLite) => u.Id);

            payload.NewsCreatorsId = { results: ids };
          }

          if (edited.events) {
            const ids = (teamItem.EventCreators || [])
             .filter((u: ISPUserLite) => u.Id !== edited.userId)
              .map((u: ISPUserLite) => u.Id);

            payload.EventCreatorsId = { results: ids };
          }

          if (edited.broadcast) {
            const ids = (teamItem.BroadcastCreators || [])
             .filter((u: ISPUserLite) => u.Id !== edited.userId)
              .map((u: ISPUserLite) => u.Id);

            payload.BroadcastCreatorsId = { results: ids };
          }

          if (edited.banner) {
            const ids = (teamItem.BrandCreators || [])
              .filter((u: ISPUserLite) => u.Id !== edited.userId)
              .map((u: ISPUserLite) => u.Id);

            payload.BrandCreatorsId = { results: ids };
          }
        }


      const digest = await this.getRequestDigest();
      const updateUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('TeamCMList')/items(${teamItem.Id})`;

      const res = await fetch(updateUrl, {
        method: "POST",
        headers: {
          "Accept": "application/json;odata=nometadata",
          "Content-Type": "application/json;odata=verbose",
          "X-RequestDigest": digest,
          "IF-MATCH": "*",
          "X-HTTP-Method": "MERGE"
        },
        body: JSON.stringify(payload)
      });

     if (!res.ok) {
      const errorObj = {
        status: res.status
      };
      throw errorObj;
    }

       this.setState({ editRow: undefined }); 
      await this.loadTeamCMData();
      await this.onFilterChange(edited.teamName, this.state.selectedRole);

      // ✅ Show success modal
      this.showMessage(
          "Success",
          `${edited.name} removed successfully ✅`
        );

    } catch (error) {
        ErrorService.logError("deleteUserFromTeamConfirmed", error);

        this.showMessage(
          "Error",
          ErrorService.getUserMessage(error)
        );
      }
  };
  private deleteUserFromTeam = (): void => {
    const edited = this.state.editRow;
    if (!edited) return;

    this.showMessage(
      "Confirm Delete",
      `Remove ${edited.name} from  ${edited.teamName}?`,
      "CONFIRM",
      async () => {
        await this.deleteUserFromTeamConfirmed(edited);
      }
    );
  };
  
  private applyBulkChanges = async (): Promise<void> => {
    try {
      const teamName = this.state.selectedTeam;
      if (!teamName) {
        alert("Please select a Team Name. ");
        return;
      }

      const teamItem = await this.getTeamItem(teamName);
      if (!teamItem) {
        alert("Team not found");
        return;
      }

      // ✅ Payload ONLY for Yes/No columns
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const payload: any = {
        __metadata: { type: "SP.Data.TeamCMListListItem" },
        // Corporate News
        IsCorpNewsCreator: this.state.bulkNewsCorporate,
        // DL Events
        IsDLEventCreator: this.state.bulkEventsDL,
        // DL Broadcast
        IsDLBroadcastCreator: this.state.bulkBroadcastDL,
        IsCorpBrandCreator :this.state.bulkBrandCorp
      };

      const digest = await this.getRequestDigest();

      const updateUrl =
        `${this.props.context.pageContext.web.absoluteUrl}` +
        `/_api/web/lists/getbytitle('TeamCMList')/items(${teamItem.Id})`;

      const res = await fetch(updateUrl, {
        method: "POST",
        headers: {
          "Accept": "application/json;odata=nometadata",
          "Content-Type": "application/json;odata=verbose",
          "X-RequestDigest": digest,
          "IF-MATCH": "*",
          "X-HTTP-Method": "MERGE"
        },
        body: JSON.stringify(payload)
      });

      if (!res.ok) {
          const errorObj = {
            status: res.status
          };
          throw errorObj;
        }
      //alert("Bulk rules updated successfully. ✅");
      
      // 🔄 Reload UI
      await this.loadTeamCMData();
     // await this.refreshBulkFlagsForTeam(teamName);
      this.showMessage("Success", "Records updated successfully ✅");


    } catch (error) {
          ErrorService.logError(
            "applyBulkChanges",
            error
          );

          this.showMessage(
            "Error",
            ErrorService.getUserMessage(error)
          );
        }
  };

  private isEditRowValid = (): boolean => {
  const { editRow } = this.state;
  if (!editRow) return false;

  if (!editRow.userId || editRow.userId === 0) {
    this.showMessage(
      "Invalid User",
      "Please select a valid user before saving."
    );
    return false;
  }

  // ✅ Only validate permissions for Creator
  if (editRow.role === "Content Creator") {
    if (
      !editRow.news &&
      !editRow.events &&
      !editRow.broadcast &&
      !editRow.banner
    ) {
      this.showMessage(
        "Permission Required",
        "Please assign at least one permission: News, Events, Broadcast or Banner."
      );
      return false;
    }
  }

  return true;
};

  // -----------------Search text box ----------------//
  private applyFilters = (
    team: string,
    role: string,
    searchText: string
  ): void => {

    const text = searchText.toLowerCase();

    const filtered = this.state.rows.filter(r =>
      (team === '' || r.teamName === team) &&
      (role === '' || r.role === role) &&
      (
        (r.name || "").toLowerCase().includes(text) ||
      (r.email || "").toLowerCase().includes(text) ||
      (r.role || "").toLowerCase().includes(text) ||
      (r.teamName || "").toLowerCase().includes(text)
      )
    );

    this.setState({
      selectedTeam: team,
      selectedRole: role,
      searchText,
      filteredRows: filtered,
      currentPage: 1 
    });
  };

  //=================Pagination code ===============//
  private getPaginatedRows = (): IUserPermissionRow[] => {
      const { filteredRows, currentPage, pageSize } = this.state;
      const start = (currentPage - 1) * pageSize;
      return filteredRows.slice(start, start + pageSize);
    };

    private getTotalPages = (): number => {
      return Math.ceil(this.state.filteredRows.length / this.state.pageSize);
    };

    private onPageChange = (page: number): void => {
      this.setState({ currentPage: page });
    };

    private onPageSizeChange = (size: number): void => {
      this.setState({ pageSize: size, currentPage: 1 });
    };

 // ==============user photo ================//

    private getUserPhoto = (email: string): string => {
  return `${this.props.context.pageContext.web.absoluteUrl}/_layouts/15/userphoto.aspx?size=S&accountname=${encodeURIComponent(email)}`;
};

  // ================= RENDER =================

  public render(): React.ReactElement<ICphAdminViewProps> {

      //  BLOCK everything until admin check completes
    

        // only admin reaches here
        if (this.state.loading) {
          return <div>Loading...</div>;
        }

      // if (this.state.loading) return <div>Loading...</div>;
     
        //  ROUTING
            if (this.state.currentView === "CREATE") {
              return (
                <CreateUser
                context={this.props.context} 
                  onBack={() => this.setState({ currentView: "LIST" })}
                  onSuccess={async (teamName?: string) => {
                      await this.loadTeamCMData();   //  reload data
                      //  Auto-select newly created team
                      if (teamName) {
                       await this.onFilterChange(teamName, "");
                      }
                    }}
                />
              );
            }


    return (
       <section className={styles.cphTeamCm}>
        <div className="d-flex justify-content-between align-items-center">
          <h5 className={styles.pageTitle}>CPH Admin Dashboard</h5> 
         
            <div className="ms-auto d-flex gap-2">
               <Button
              onClick={() => this.setState({ currentView: "CREATE" })}
              className={`${styles.primaryBtn} btn`}
              >
              <i className="bi bi-people me-2" />
              Create
            </Button>
                <Button className={styles.primaryOutlineBtn}
                onClick={() =>
                window.open(
                  this.props.context.pageContext.web.absoluteUrl,
                  "_blank"
                )
              }>
                <i className="bi bi-speedometer2 me-2" />
                Cph Dashboard
                </Button>
             </div>
        </div>
        {/* <div className={styles.filters}> */}
        <Row className="mb-4 g-3">
          <Col xs={12} sm={6} md={3}>
            <Form.Group controlId="teamFilter">
              <Form.Label className={styles.floatingLabelStyle}>
                Team
              </Form.Label>

              <Form.Select
                className={styles.inputBox}
                value={this.state.selectedTeam}
                  onChange={(e) =>
                      this.applyFilters(
                        e.target.value,
                        this.state.selectedRole,
                        this.state.searchText
                        ) 
                     }
                >
                {this.state.rows.length === 0 && (
                  <option value="">No Team Name added</option>
                )}
    
              {this.state.teams.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
              </Form.Select>
            </Form.Group>
          </Col>

          <Col xs={12} sm={6} md={3}>
            <Form.Group controlId="roleFilter">
              <Form.Label className={styles.floatingLabelStyle}>
                Role
              </Form.Label>

              <Form.Select
                className={styles.inputBox}
                value={this.state.selectedRole}
                  onChange={(e) =>
                    this.applyFilters(
                      this.state.selectedTeam,
                      e.target.value,
                      this.state.searchText
                    )
                }
              >
                <option value="">All Roles</option>
                <option value="Content Creator">Content Creator</option>
                <option value="Content Approver">Content Approver</option>
                <option value="Content Manager">Content Manager</option>
              </Form.Select>
            
            </Form.Group>
          </Col>
        </Row>


        <div
          className="d-none"
          style={{
            marginTop: "15px",
            padding: "12px",
            border: "1px solid #dee2e6",
            borderRadius: "5px",
            background: "#fff",
            display: "grid",
            gridTemplateColumns: "repeat(auto-fit, minmax(240px, 1fr))",
            gap: "16px",
            alignItems: "center",
          }}
        >
          <label style={{ display: "flex", alignItems: "center" }}>
            <input
              type="checkbox"
              checked={this.state.bulkNewsCorporate}
              onChange={(e) =>
                this.setState({ bulkNewsCorporate: e.target.checked })
              }
            />
            &nbsp; Allow News for Corporate
          </label>

          <label style={{ display: "flex", alignItems: "center" }}>
            <input
              type="checkbox"
              checked={this.state.bulkEventsDL}
              onChange={(e) =>
                this.setState({ bulkEventsDL: e.target.checked })
              }
            />
            &nbsp; Allow Events for DL
          </label>

          <label style={{ display: "flex", alignItems: "center" }}>
            <input
              type="checkbox"
              checked={this.state.bulkBroadcastDL}
              onChange={(e) =>
                this.setState({ bulkBroadcastDL: e.target.checked })
              }
            />
            &nbsp; Allow Broadcast for DL
          </label>

          <label style={{ display: "flex", alignItems: "center" }}>
            <input
              type="checkbox"
              checked={this.state.bulkBrandCorp}
              onChange={(e) =>
                this.setState({ bulkBrandCorp: e.target.checked })
              }
            />
            &nbsp; Allow Brand for Corp
          </label>

          {/* Action button */}
          <div style={{ justifySelf: "end" }}>
            <Button
              onClick={this.applyBulkChanges}
              className={`${styles.primaryBtn} btn`}
            >
              Apply Changes
            </Button>
          </div>
        </div>

        <Card className={`${styles.cardCommon} mt-3`}>
          <div
            className={`${styles.tableCardHeader} card-header p-3 d-flex justify-content-end align-items-center`}
          >
            {/* SEARCH */}
            <div className="col-md-4 me-3">
              <div className="input-group">
                <span className="input-group-text bg-white border-end-0">
                  <i className="bi bi-search" />
                </span>

                <input
                  type="text"
                  className={`form-control border-start-0 ${styles.noFocus}`}
                  placeholder="Search..."
                  value={this.state.searchText}
                    onChange={(e) =>
                      this.applyFilters(
                        this.state.selectedTeam,
                        this.state.selectedRole,
                        e.target.value
                      )
                    }
                />
              </div>
            </div>
            <i
              className={`${styles.addUserIcon} bi bi-person-plus me-3 fs-5`}
              onClick={this.addNewRow}
              title="Add User"
              style={{ cursor: "pointer" }}
            />
          </div>

          <div className="card-body">
           
            <Table responsive className={`${styles.table} mt-0 mb-0`} >
              <thead>
                <tr>
                  <th>S.No</th>
                  <th>Photo</th>
                  <th>Name</th>
                  <th>Role</th>
                  <th>News</th>
                  <th>Events</th>
                  <th>Broadcast</th>
                  <th>Banner</th>
                  <th>Action</th>
                </tr>
              </thead>
              <tbody>
                {!this.state.filteredRows ||
                this.state.filteredRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={8} // fixed colSpan to match 8 columns
                      style={{
                        textAlign: "center",
                        padding: "20px",
                        fontWeight: 500,
                      }}
                    >
                      No Records Available
                    </td>
                  </tr>
                ) : (
                  
                  this.getPaginatedRows().map((r, i) => {
                    const isEdit = this.state.editRow?.rowKey === r.rowKey;          
               
                    return (
                      <tr key={r.rowKey}>
                        {/* <td>{i + 1}</td> */}
                        <td >
                              {(this.state.currentPage - 1) * this.state.pageSize + i + 1}
                          </td>
                          <td >
                              <img
                                src={this.getUserPhoto(r.email)}
                                alt={r.name}
                                title={r.name}
                                style={{
                                  width: "32px",
                                  height: "32px",
                                  borderRadius: "50%",
                                  objectFit: "cover"
                                }}
                                onError={(e) => {
                                  (e.target as HTMLImageElement).src =
                                    `${this.props.context.pageContext.web.absoluteUrl}/_layouts/15/images/person.png`;
                                }}
                              />
                            </td>


                        <td style={{ fontWeight: 600 }}>
                          {isEdit ? (
                            <>
                              <PeoplePicker
                                // key={r.userId}
                                key={this.state.editRow?.rowKey}
                                // key={this.state.editRow?.rowKey + "_" + this.state.editRow?.email}
                                context={this.getPeoplePickerContext()}
                                personSelectionLimit={1}
                                disabled={!this.isNewRow()}
                                principalTypes={[PrincipalType.User,PrincipalType.SharePointGroup,PrincipalType.SecurityGroup]}
                                ensureUser={true}
                                suggestionsLimit={10} 
                                defaultSelectedUsers={
                                   this.state.editRow?.name
                                  ? [this.state.editRow.name]
                                  : []
                                }
                                onChange={this.onPeoplePickerChange}
                              />
                              {this.state.validationMessage && (
                                <div className={styles.errorText}>
                                  {this.state.validationMessage}
                                </div>
                              )}
                            </>
                          ) : (
                            r.name
                          )}
                        </td>

                        <td style={{ color: "#007FC4", fontWeight: 600 }}>
                          {isEdit ? (
                            <select
                              className={`${styles.inputBox} form-control form-select`}
                              value={
                                this.state.editRow?.role || "Content Creator"
                              }
                              disabled={!this.isNewRow()}
                              onChange={(e) =>
                                this.onEditChange("role", e.target.value)
                              }
                            >
                              <option>Content Creator</option>
                              <option>Content Approver</option>
                              <option>Content Manager</option>
                            </select>
                          ) : (
                            r.role
                          )}
                        </td>

                       {(
                          ["news", "events", "broadcast", "banner"] as (keyof IUserPermissionRow)[]
                        ).map((f) => (
                          <td key={f}>
                            {isEdit ? (
                              <input
                                type="checkbox"
                                className="ms-1 form-check-input"
                                checked={Boolean(this.state.editRow?.[f])}
                                onChange={(e) =>
                                  this.onEditChange(f, e.target.checked)
                                }
                              />
                            ) : r[f] ? (
                              <i className="bi bi-check2 text-success fw-bold fs-4" />
                            ) : (
                              <i className="bi bi-x-lg text-danger fw-bold fs-6" />
                            )}
                          </td>
                        ))}

                        <td>
                          {!isEdit ? (
                            <i
                              className={`${styles.editIcon} bi bi-pencil-square fw-bold fs-6`}
                              title="Edit"
                              onClick={() => this.startEdit(r)}
                            />
                          ) : (
                            <>
                           
                                <Button
                                  className={`${styles.saveBtn} btn btn-sm me-2`}
                                  disabled={
                                    !this.state.editRow?.userId ||
                                    !!this.state.validationMessage
                                  }
                                  onClick={this.saveEdit}
                                >
                                  Save
                                </Button>
                              <Button
                                className={`${styles.cancelBtn} btn btn-sm me-2`}
                                onClick={this.cancelEdit}
                              >
                                Cancel
                              </Button>

                              {!this.isNewRow() && (
                                <Button
                                  variant="danger"
                                  size="sm"
                                  onClick={() => this.deleteUserFromTeam()}
                                >
                                  Delete
                                </Button>
                              )}
                            </>
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </Table>
          </div>

          {/* Fixed Footer placement */}
          <Card.Footer className={styles.cardFooter}>
            <div
              className={`${styles.tableFooter} d-flex align-items-center justify-content-between`}
            >
              <div className={styles.entriesInfo}>
                {/* Showing 1–10 of 15 entries */}
                Showing{" "}
                    {(this.state.currentPage - 1) * this.state.pageSize + 1}–
                    {Math.min(
                      this.state.currentPage * this.state.pageSize,
                      this.state.filteredRows.length
                    )}{" "}
                    of {this.state.filteredRows.length} entries
              </div>

              <div className="d-flex align-items-center gap-3">
                <div className="d-flex align-items-center gap-2">
                  <select
                        className="form-select"
                        style={{ width: "80px" }}
                        value={this.state.pageSize}
                        onChange={(e) =>
                          this.onPageSizeChange(parseInt(e.target.value, 10))
                        }
                      >
                        <option value={10}>10</option>
                        <option value={25}>25</option>
                        <option value={50}>50</option>
                       <option value={100}>100</option>
                      </select>
                </div>

                <Pagination size="sm" className={`${styles.customPagination} mb-0`}>
                  <Pagination.Prev
                        disabled={this.state.currentPage === 1}
                        onClick={() =>
                          this.onPageChange(this.state.currentPage - 1)
                        }
                      />

                      {Array.from({ length: this.getTotalPages() }, (_, i) => (
                        <Pagination.Item
                          key={i + 1}
                          active={i + 1 === this.state.currentPage}
                          onClick={() => this.onPageChange(i + 1)}
                        >
                          {i + 1}
                        </Pagination.Item>
                      ))}

                      <Pagination.Next
                        disabled={this.state.currentPage === this.getTotalPages()}
                        onClick={() =>
                          this.onPageChange(this.state.currentPage + 1)
                        }
                      />
                </Pagination>
              </div>
            </div>
          </Card.Footer>
        </Card>

        {this.state.showModal && (
          <div
            className="modal fade show d-block"
            style={{
              backgroundColor: "rgba(0,0,0,0.5)",
              pointerEvents: "none",
            }}
          >
            <div
              className="modal-dialog modal-dialog-centered"
              style={{ pointerEvents: "auto" }}
            >
              <div className="modal-content">
                <div className="modal-header">
                  <h5 className="modal-title">{this.state.modalTitle}</h5>
                  <button
                    className="btn-close"
                    onClick={() => this.setState({ showModal: false })}
                  />
                </div>

                <div className="modal-body">
                  <p>{this.state.modalMessage}</p>
                </div>
                <div className="modal-footer">
                  {/* ❌ NO button — ONLY for DELETE */}
                  {this.state.modalType === "CONFIRM" && (
                    <button
                      className="btn btn-secondary"
                      onClick={() => this.setState({ showModal: false })}
                    >
                      No
                    </button>
                  )}

                  {/* ✅ OK / YES */}
                  <Button
                    className={`btn ${
                      this.state.modalType === "CONFIRM"
                        ? "btn-danger"
                        : "primaryBtn"
                    }`}
                    onClick={async () => {
                      this.setState({ showModal: false });
                      await this.state.onConfirm?.();
                    }}
                  >
                    {this.state.modalType === "CONFIRM" ? "Yes" : "OK"}
                  </Button>
                </div>
              </div>
            </div>
          </div>
        )}
      </section>
    );
  }
}
