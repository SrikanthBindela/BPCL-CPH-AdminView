
import * as React from "react";
import styles from "./CphAdminView.module.scss";
import "bootstrap/dist/css/bootstrap.min.css";
import { Card, Form, Row, Col, Button, Modal } from "react-bootstrap";
import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { IPersonaProps } from "@fluentui/react";
import { IPeoplePickerContext } from "@pnp/spfx-controls-react/lib/PeoplePicker";
           
import '@fontsource/inter/500.css';
import '@fontsource/inter/600.css';
import '@fontsource/inter/700.css';

import ErrorService from "../../../Services/ErrorService";

export interface ICreateState {
  teams: ITeam[];
  selectedTeam: string;
  primaryManagers: IPersonaProps[];
  approvers: IPersonaProps[];
  newsCreators: IPersonaProps[];
  eventCreators: IPersonaProps[];
  broadcastCreators: IPersonaProps[];
  brandCreators: IPersonaProps[];
  // goveranceCreators:IPersonaProps[];
  // ReportCreators:IPersonaProps[];

  isCorpNews: boolean;
  isDLBroadcast: boolean;
  isDLEvent: boolean;
  isCorpBrand: boolean;

  isNewsCreator: boolean;
  isEventCreator: boolean;
  isBroadcastCreator: boolean;
  isBrandCreator: boolean;
  // isGoveranceCreator : boolean;
  // isReportCreator: boolean;

  showTeamExistsModal: boolean;
  showSuccessModal: boolean;
   primaryManagersError: boolean;
  approversError: boolean;

  showModal: boolean;
  modalTitle: string;
  modalMessage: string;
  onModalOk?: () => void;
}

export interface ICreateProps {
  context: WebPartContext;
  onBack: () => void; 
  onSuccess: (teamName?: string) => void;   // 🔥 NEW
}

interface ITeam {
  Id: number;
  TeamName: string;
}

export default class Create extends React.Component<ICreateProps, ICreateState> {
  constructor(props: ICreateProps) {
    super(props);
    this.state = {
      teams: [],
      selectedTeam: "",
      primaryManagers: [],
      approvers: [],
      newsCreators: [],
      eventCreators: [],
      broadcastCreators: [],
      brandCreators: [],
      // goveranceCreators:[],
      // ReportCreators:[],

      isCorpNews: false,
      isDLBroadcast: false,
      isDLEvent: false,
      isCorpBrand : false,

      isNewsCreator: true,
      isEventCreator: true,
      isBroadcastCreator: true,
      isBrandCreator: false,
      // isGoveranceCreator : true,
      //  isReportCreator: true,

      showTeamExistsModal: false,
      showSuccessModal: false,
      primaryManagersError: false,
      approversError: false,
       showModal: false,
        modalTitle: "",
        modalMessage: "",
        onModalOk: undefined
    };
  }

  /* -------------------- */
  /* People Picker Context */
  /* -------------------- */

private getPeoplePickerContext(): IPeoplePickerContext {
  return {
    absoluteUrl: this.props.context.pageContext.web.absoluteUrl,
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    spHttpClient: this.props.context.spHttpClient as any,
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    msGraphClientFactory: this.props.context.msGraphClientFactory as any
  };
}

  public async componentDidMount(): Promise<void> {
    await this.loadTeams();
  }

  /* ------------------ Check Team Exists in TeamCM ------------------ */
  // private checkTeamExists = async (teamName: string): Promise<boolean> => {
  //   if (!teamName) return false;

  //   const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('TeamCMList')/items?$filter=TeamName/TeamName eq '${teamName}'&$top=1&$select=Id,TeamName/Title&$expand=TeamName`;

  //   try {
  //     const res = await fetch(url, { headers: { Accept: "application/json;odata=nometadata" } });
  //     if (!res.ok) {
  //      // const err = await res.text();
  //      // console.error("❌ Error checking List:",err);
  //       return false;
  //     }
  //     const data = await res.json();
  //     return data.value.length > 0;
  //   } catch (error) {
  //     console.error("❌ Exception checking TeamCMList:");
  //     return false;
  //   }
  // };

  private checkTeamExists = async (teamName: string): Promise<boolean> => {
  if (!teamName) return false;

  try {
    const url =
      `${this.props.context.pageContext.web.absoluteUrl}` +
      `/_api/web/lists/getbytitle('TeamCMList')/items` +
      `?$filter=TeamName/TeamName eq '${teamName}'` +
      `&$top=1&$select=Id,TeamName/Title&$expand=TeamName`;

    const res = await fetch(url, {
      headers: { Accept: "application/json;odata=nometadata" }
    });

    if (!res.ok) {
      throw new Error(`HTTP Error: ${res.status}`);
    }

    const data = await res.json();

    return data.value.length > 0;

  } catch (error) {

    ErrorService.logError("checkTeamExists", error);

    return false;
  }
};


private onTeamNameChange = (e: React.ChangeEvent<HTMLSelectElement>): void => {
  this.setState({ selectedTeam: e.target.value });
};

  /* -------------------- */
  /* Load Team Names */
  /* -------------------- */

//   private async loadTeams(): Promise<void> {
//   const baseUrl = this.props.context.pageContext.web.absoluteUrl;

//   // 1️⃣ Get all teams from TeamSiteMaster
//   const teamMasterRes = await fetch(
//     `${baseUrl}/_api/web/lists/getbytitle('TeamSiteMaster')/items?$select=Id,TeamName`,
//     { headers: { Accept: "application/json;odata=nometadata" } }
//   );
//   const teamMasterData = await teamMasterRes.json();

//   // 2️⃣ Get already used teams from TeamCMList
//   const teamCMRes = await fetch(
//     `${baseUrl}/_api/web/lists/getbytitle('TeamCMList')/items?$select=TeamName/TeamName&$expand=TeamName`,
//     { headers: { Accept: "application/json;odata=nometadata" } }
//   );
//   const teamCMData = await teamCMRes.json();

//   // 3️⃣ Create set of used team names
//   const usedTeamNames = new Set(
//     // teamCMData.value.map((i: any) => i.TeamName?.TeamName)
//     teamCMData.value.map((i: { TeamName?: { TeamName?: string } }) => i.TeamName?.TeamName)
//   );

//   // 4️⃣ Filter only unused teams
//   const availableTeams = teamMasterData.value.filter(
//     (t: ITeam) => !usedTeamNames.has(t.TeamName)
//   );

//   this.setState({ teams: availableTeams });
// }

private async loadTeams(): Promise<void> {

  try {

    const baseUrl = this.props.context.pageContext.web.absoluteUrl;

    const teamMasterRes = await fetch(
      `${baseUrl}/_api/web/lists/getbytitle('TeamSiteMaster')/items?$select=Id,TeamName`,
      {
        headers: {
          Accept: "application/json;odata=nometadata"
        }
      }
    );

    if (!teamMasterRes.ok) {
    throw new Error(`HTTP ${teamMasterRes.status}`);
    }

    const teamMasterData = await teamMasterRes.json();

    const teamCMRes = await fetch(
      `${baseUrl}/_api/web/lists/getbytitle('TeamCMList')/items?$select=TeamName/TeamName&$expand=TeamName`,
      {
        headers: {
          Accept: "application/json;odata=nometadata"
        }
      }
    );

    if (!teamCMRes.ok) {
      throw new Error(`HTTP ${teamCMRes.status}`);
    }

    const teamCMData = await teamCMRes.json();

    const usedTeamNames = new Set(
      teamCMData.value.map(
        (i: { TeamName?: { TeamName?: string } }) =>
          i.TeamName?.TeamName
      )
    );

    const availableTeams = teamMasterData.value.filter(
      (t: ITeam) => !usedTeamNames.has(t.TeamName)
    );

    this.setState({
      teams: availableTeams
    });

  } catch (error: unknown) {

    ErrorService.logError("loadTeams", error);

    this.setState({
      showModal: true,
      modalTitle: "Error",
      modalMessage: ErrorService.getUserMessage(error),
      onModalOk: () => this.setState({ showModal: false })
    });
  }
}


  /* -------------------- */
  /* Ensure Users */
  /* -------------------- */
  //eslint-disable-next-line @typescript-eslint/no-explicit-any
   private async ensureUsers(users: any[]): Promise<number[]> {
    const ids: number[] = [];
    for (const u of users) {
      const login = u.loginName || u.secondaryText || u.text;
      if (!login) continue;
      const res = await fetch(
        `${this.props.context.pageContext.web.absoluteUrl}/_api/web/ensureuser`,
        {
          method: "POST",
          headers: {
            "Accept": "application/json;odata=nometadata",
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": await this.getDigest()
          },
          body: JSON.stringify({ logonName: login })
        }
      );
      const data = await res.json();
      if (data?.Id) ids.push(Number(data.Id));
    }
    return ids;
  }



  private onSave = async (): Promise<void> => {
  try {
    // ---------------------------
    // 1️⃣ Validation
    // ---------------------------
    if (!this.state.selectedTeam) {
      this.setState({
        showModal: true,
        modalTitle: "Validation Error",
        modalMessage: "Please select a Team Name.",
        onModalOk: () => this.setState({ showModal: false })
      });
      return;
    }

    if (!this.state.primaryManagers || this.state.primaryManagers.length === 0) {
      this.setState({
        showModal: true,
        modalTitle: "Validation Error",
        modalMessage: "Content Manager is required.",
        onModalOk: () => this.setState({ showModal: false })
      });
      return;
    }

    if (!this.state.approvers || this.state.approvers.length === 0) {
      this.setState({
        showModal: true,
        modalTitle: "Validation Error",
        modalMessage: "Approver is required.",
        onModalOk: () => this.setState({ showModal: false })
      });
      return;
    }

    // ---------------------------
    // 2️⃣ Check if team exists
    // ---------------------------
    const exists = await this.checkTeamExists(this.state.selectedTeam);
    if (exists) {
      this.setState({
        showModal: true,
        modalTitle: "Team Already Exists",
        modalMessage: "The selected Team Name already exists in TeamCMList. Please select another Team Name.",
        onModalOk: () => this.setState({ showModal: false, selectedTeam: "" })
      });
      return;
    }

    // ---------------------------
    // 3️⃣ Prepare payload
    // ---------------------------
    const managerIds   = await this.ensureUsers(this.state.primaryManagers);
    const approverIds  = await this.ensureUsers(this.state.approvers);
    const newsIds      = await this.ensureUsers(this.state.newsCreators);
    const eventIds     = await this.ensureUsers(this.state.eventCreators);
    const broadcastIds = await this.ensureUsers(this.state.broadcastCreators);
    const brandIds     = await this.ensureUsers(this.state.brandCreators);
    
   
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const payload:Record<string, unknown>  = {
      __metadata: { type: "SP.Data.TeamCMListListItem" },
      TeamNameId: this.getLookupId(this.state.teams, this.state.selectedTeam),
      PrimaryContentManagerId: { results: managerIds },
      ApproversId: { results: approverIds },
      NewsCreatorsId: { results: newsIds },
      EventCreatorsId: { results: eventIds },
      BroadcastCreatorsId: { results: broadcastIds },
      BrandCreatorsId: { results: brandIds },

      IsCorpNewsCreator: this.state.isCorpNews,
      IsDLEventCreator: this.state.isDLEvent,
      IsDLBroadcastCreator: this.state.isDLBroadcast,
      IsCorpBrandCreator :this.state.isCorpBrand,

      IsNewsCreator: this.state.isNewsCreator,
      IsEventCreator: this.state.isEventCreator,
      IsBroadcastCreator: this.state.isBroadcastCreator,
      IsBrandCreator: this.state.isBrandCreator,
    };

    const digest = await this.getDigest();
    const saveUrl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('TeamCMList')/items`;

    const res = await fetch(saveUrl, {
      method: "POST",
      headers: {
        "Accept": "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": digest
      },
      body: JSON.stringify(payload)
    });

    if (!res.ok) {
    //  const errText = await res.text();
     // console.error(" SharePoint Save Error:", errText);
        console.error("Error while Saving sharepoint list data");
      this.setState({
        showModal: true,
        modalTitle: "Error",
       // modalMessage: "Save failed ❌\n" + errText,
        modalMessage: "Save failed " ,
        onModalOk: () => this.setState({ showModal: false })
      });
      return;
    }

    // ---------------------------
    // 4️⃣ Success
    // ---------------------------
    this.setState({
      showModal: true,
      modalTitle: "Success",
      modalMessage: "Saved Successfully ✅",
      onModalOk: () => {
        this.setState({ showModal: false });
         // Notify parent to reload data
        this.props.onSuccess(this.state.selectedTeam);
        this.props.onBack(); // Navigate back
      }
    });

  } catch (error) {

  ErrorService.logError("onSave", error);
    this.setState({
      showModal: true,
      modalTitle: "Error",
      modalMessage: ErrorService.getUserMessage(error),
      onModalOk: () => this.setState({ showModal: false })
    });
  }
};

  /* -------------------- */
  /* Helpers */
  /* -------------------- */
  // private async getDigest(): Promise<string> {
  //   const res = await fetch(`${this.props.context.pageContext.web.absoluteUrl}/_api/contextinfo`, {
  //     method: "POST",
  //     headers: { "Accept": "application/json;odata=nometadata" }
  //   });
  //   const data = await res.json();
  //   return data.FormDigestValue;
  // }
private async getDigest(): Promise<string> {

  try {

    const res = await fetch(
      `${this.props.context.pageContext.web.absoluteUrl}/_api/contextinfo`,
      {
        method: "POST",
        headers: {
          Accept: "application/json;odata=nometadata"
        }
      }
    );

    if (!res.ok) {
      throw new Error(`HTTP Error: ${res.status}`);
    }

    const data = await res.json();

    return data.FormDigestValue;

  } catch (error) {

    ErrorService.logError("getDigest", error);

    throw error;
  }
}
  private getLookupId(arr: ITeam[], value: string): number {
    const item = arr.find(t => t.TeamName === value);
    if (!item) throw new Error("Team lookup not found for: " + value);
    return Number(item.Id);
  }
  /* ---------------------------------- */
  /* Render */
  /* ---------------------------------- */
  public render(): JSX.Element {

    return (
    <section className={`${styles.defineUserRole} py-4`}>
        <Card className={`${styles.cardCommon} p-3 p-md-4`}>
                <Card.Body className="pt-0">
                  <div className="d-flex justify-content-between align-items-center">
                    <h4 className={styles.pageTitle}>CPH Admin</h4>
                    
                  </div>
                  <Form>
                    <Row className="g-3">
                      <Col xs={12} md={4}>
                        <Form.Label className={styles.floatingLabelStyle}>
                          Team Name <span className={styles.required}>*</span>
                        </Form.Label>
                         <Form.Select required className={styles.inputBox}
                            value={this.state.selectedTeam}
                            // onChange={e => this.setState({ selectedTeam: e.target.value })}
                            onChange={this.onTeamNameChange}
                          >
                            <option value="">Select</option>
                            {this.state.teams.map(t => (
                              <option key={t.Id} value={t.TeamName}>
                                {t.TeamName}
                              </option>
                            ))}
                          </Form.Select>
                        
                      </Col>
                      </Row>

                      <Row className="g-3 mt-1">
                      <Col xs={12} className="mt-3">
                      <label className={`${styles.floatingLabelStyle}`}>Content Managers <span style={{color: 'red'}}>*</span></label>
                           <PeoplePicker
                                context={this.getPeoplePickerContext()}
                                personSelectionLimit={10}
                                principalTypes={[PrincipalType.User]}
                                // onChange={(users) => this.setState({ primaryManagers: users })}
                                 onChange={(users) => this.setState({ primaryManagers: users, primaryManagersError: false })}
                                />
                                {this.state.primaryManagersError && (
                                  <div style={{ color: "red", fontSize: "12px" }}>Content Manager is required</div>
                                )}
                      </Col>
                      
                      <Col xs={12} className="mt-3">
                       <label className={`${styles.floatingLabelStyle}`}>Approvers <span style={{color: 'red'}}>*</span></label>
                          <PeoplePicker
                                context={this.getPeoplePickerContext()}
                                personSelectionLimit={10}
                                principalTypes={[PrincipalType.User]}
                                // onChange={(users) => this.setState({ approvers: users })} />
                                onChange={(users) => this.setState({ approvers: users, approversError: false })}
                                />
                                {this.state.approversError && (
                                  <div style={{ color: "red", fontSize: "12px" }}>Approvers is required</div>
                                )}
                        
                      </Col>

                      <Col xs={12} className="mt-2">
                            <Row className="mb-0 g-3 mt-1">
                              <Col xs={12} md={4}>
                                <Form.Check
                                  inline
                                  type="checkbox"
                                  id="create-switch-news" 
                                  label="Allows News Creation"
                                  className={`me-3 ${styles.switchLabelStyle}`}
                                  checked={this.state.isNewsCreator}
                                  onChange={e => this.setState({ isNewsCreator: e.target.checked })}
                                />
                              </Col>
        
                              <Col xs={12} md={8}>
                                <Row>
                                  <Col xs={12} md={3}>
                                <Form.Label className={`${styles.floatingLabelStyle} me-5`}>
                                    Allow News For
                                </Form.Label>
                                </Col>
                                  <Col xs={12} md={9}>
                                    <Row>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                  inline
                                  type="checkbox"
                                  id="corporate"
                                  label="Corporate"
                                  value="Corporate"
                                  name="allowNewsFor"
                                  checked={this.state.isCorpNews}
                                  onChange={e => this.setState({ isCorpNews: e.target.checked })}
                                />
                                      </Col>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                  inline
                                  type="checkbox"
                                  id="myTeam"
                                  label="My Team"
                                  value="My Team"
                                  name="allowNewsFor"
                                  checked={true}
                                  disabled={true}
                                />
                                      </Col>
                                    </Row>
                                 
                                
                               
                                </Col>
                                </Row>
                              </Col>
                            </Row>
                      </Col>
        
                      <Col xs={12} className="mt-1">
                            <label className={`${styles.floatingLabelStyle}`}>News Creators</label>
                              <PeoplePicker
                                    context={this.getPeoplePickerContext()}
                                    personSelectionLimit={10}
                                    principalTypes={[PrincipalType.User]}
                                    onChange={(users) => this.setState({ newsCreators: users })}
                                />
                          
                      </Col>
                        
                      <Col xs={12} className="mt-2">
                        <Row className="mb-0 g-3 mt-1">
                          <Col xs={12} md={4}>
                                <Form.Check
                                  inline
                                  type="checkbox"
                                  id="create-switch-event" 
                                  label="Allows Events Creation"
                                  className={`me-3 ${styles.switchLabelStyle}`}
                                  checked={this.state.isEventCreator}
                                  onChange={e => this.setState({ isEventCreator: e.target.checked })}
                                />
                          </Col>
        
                          <Col xs={12} md={8}>
                              <Row>
                                  <Col xs={12} md={3}>
                                <Form.Label className={`${styles.floatingLabelStyle} me-5`}>
                                  Allow Events For
                                </Form.Label>
                                </Col>
                                <Col xs={12} md={9}>
                                  <Row>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                    inline
                                    type="checkbox"
                                    id="myTeamEvents"
                                    label="My Team"
                                    value="My Team"
                                    name="allowEventsFor"
                                    checked={true}
                                    disabled={true}
                                  />
                                      </Col>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                        inline
                                        type="checkbox"
                                        label="DL"
                                        checked={this.state.isDLEvent}
                                        onChange={e => this.setState({ isDLEvent: e.target.checked })}
                                    />
                                      </Col>
                                    </Row>
                                  
                                  
                                  </Col>
                                </Row>
                          </Col>
                        </Row>
                      </Col>

                      <Col xs={12} className="mt-1">
                              <label className={`${styles.floatingLabelStyle}`}>Event Creators</label>
                                <PeoplePicker
                                    context={this.getPeoplePickerContext()}
                                    personSelectionLimit={10}
                                    principalTypes={[PrincipalType.User]}
                                    onChange={(users) => this.setState({ eventCreators: users })}
                                />
                      </Col>
                    
                      <Col xs={12} className="mt-2">
                            <Row className="mb-0 g-3 mt-1">
                              <Col xs={12} md={4}>
                                <Form.Check
                                  inline
                                  type="checkbox"
                                  id="create-switch-Broadcasts" 
                                  label="Allows Broadcasts Creation"
                                  className={`me-3 ${styles.switchLabelStyle}`}
                                  checked={this.state.isBroadcastCreator}
                                  onChange={e => this.setState({ isBroadcastCreator: e.target.checked })}
                                />
                              </Col>
                              <Col xs={12} md={8}>
                                <Row>
                                  <Col xs={12} md={3}>
                                <Form.Label className={`${styles.floatingLabelStyle} me-5`}>
                                  Allow BroadCast For
                                </Form.Label>
                                  </Col>
                                  <Col xs={12} md={9}>
                                  <Row>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                    inline
                                    type="checkbox"
                                    id="myTeamBroadcast"
                                    label="My Team"
                                    value="My Team"
                                    name="allowEventsFor"
                                    checked={true}
                                    disabled={true}
                                  />
                                      </Col>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                        inline
                                        type="checkbox"
                                        label="DL"
                                        checked={this.state.isDLBroadcast}
                                        onChange={e => this.setState({ isDLBroadcast: e.target.checked })}
                                    />
                                      </Col>
                                    </Row>
                                  
                                  
                                  </Col>
                                  </Row>
                              </Col>
                            </Row>
                      </Col>
                          
                      <Col xs={12} className="mt-1">
                            <label className={`${styles.floatingLabelStyle}`}>Broadcast Creators</label>
                                <PeoplePicker
                                        context={this.getPeoplePickerContext()}
                                        personSelectionLimit={10}
                                        principalTypes={[PrincipalType.User]}
                                        onChange={(users) => this.setState({ broadcastCreators: users })}
                                />
                      </Col>
                        
                      <Col xs={12} className="mt-2">
                            <Row className="mb-0 g-3 mt-1">
                              <Col xs={12} md={4}>
                                <Form.Check
                                  inline
                                  type="checkbox"
                                  id="allow-brand-creation"
                                  label="Allows  Banner Creation"
                                  className={`me-3 ${styles.switchLabelStyle}`}
                                  checked={this.state.isBrandCreator}
                                  onChange={e => this.setState({ isBrandCreator: e.target.checked })}
                                />
                              </Col>
                              <Col xs={12} md={8}>
                                <Row>
                                  <Col xs={12} md={3}>
                                    <Form.Label className={`${styles.floatingLabelStyle} me-5`}>
                                      Allow Brand For
                                    </Form.Label>
                                  </Col>
                                  <Col xs={12} md={9}>
                                    <Row>
                                      <Col xs={12} md={3}>
                                        <Form.Check
                                      inline
                                      type="checkbox"
                                      label="Corporate"
                                      checked={this.state.isCorpBrand}
                                      onChange={e => this.setState({ isCorpBrand: e.target.checked })}
                                    />
                                      </Col>
                                      {/* <Col xs={12} md={3}>
                                      
                                      </Col> */}
                                    </Row>
                                    
                                </Col>
                                </Row>
                              </Col>
                            </Row>
                      </Col>
                          
                      <Col xs={12} className="mt-1">
                              <label className={`${styles.floatingLabelStyle}`}>Brand Creators</label>
                                    <PeoplePicker
                                        context={this.getPeoplePickerContext()}
                                        personSelectionLimit={10}
                                        principalTypes={[PrincipalType.User]}
                                        onChange={(users) => this.setState({ brandCreators: users })}
                                    />
                      </Col>
                       {/* <Col>
                        <Form.Check
                          type="switch"
                          id="allow-goverance-creation"
                          label="Allows goverance Creation"
                          className={`me-3 ${styles.switchLabelStyle}`}
                          checked={this.state.isGoveranceCreator}
                          onChange={e => this.setState({ isGoveranceCreator: e.target.checked })}
                        />
                      </Col>
                      <Col xs={12}>
                           <label>Governance Creators</label>
                                <PeoplePicker
                                    context={this.getPeoplePickerContext()}
                                    personSelectionLimit={10}
                                    principalTypes={[PrincipalType.User]}
                                    onChange={(users) => this.setState({ goveranceCreators: users })}
                                />
                      </Col>
                        <Col>
                        <Form.Check
                          type="switch"
                          id="allow-report-creation"
                          label="Allows Report Creation"
                          className={`me-3 ${styles.switchLabelStyle}`}
                          checked={this.state.isReportCreator}
                          onChange={e => this.setState({ isReportCreator: e.target.checked })}
                        />
                      </Col>
                      <Col xs={12}>
                           <label>Report Creators</label>
                                <PeoplePicker
                                    context={this.getPeoplePickerContext()}
                                    personSelectionLimit={10}
                                    principalTypes={[PrincipalType.User]}
                                    onChange={(users) => this.setState({ ReportCreators: users })}
                                />
                      </Col> */}
                    </Row>
                    <div className="d-flex justify-content-end gap-2 mt-3">
                          <Button className={`${styles.primaryOutlineBtn} btn`} onClick={this.props.onBack}> Cancel
                          </Button>
                          <Button className={`${styles.primaryBtn} btn`} onClick={this.onSave}>Submit</Button>
                          {/* <Button variant="secondary" onClick={this.props.onBack}>Back</Button>
           */}
                    </div>
        
                  </Form>
                </Card.Body>
        </Card>
        {/* Team Exists Modal */}
       <Modal
          show={this.state.showTeamExistsModal}
          onHide={() => this.setState({ showTeamExistsModal: false })}
          centered
        >
          <Modal.Header closeButton>
            <Modal.Title>Team Already Exists</Modal.Title>
          </Modal.Header>
          <Modal.Body>
            The selected Team Name already exists. Please select another Team Name.
          </Modal.Body>
          <Modal.Footer>
            <Button variant="secondary" onClick={() => this.setState({ showTeamExistsModal: false })}>OK</Button>
          </Modal.Footer>
        </Modal>
        {/* Success Modal */}
        <Modal
              show={this.state.showModal}
              onHide={() => this.state.onModalOk?.()}
              centered
            >
              <Modal.Header closeButton>
                <Modal.Title>{this.state.modalTitle}</Modal.Title>
              </Modal.Header>
              <Modal.Body>
                {this.state.modalMessage}
              </Modal.Body>
              <Modal.Footer>
                <Button variant="secondary" onClick={() => this.state.onModalOk?.()}>
                  OK
                </Button>
              </Modal.Footer>
            </Modal>

      </section>
      
    );
  }
}
