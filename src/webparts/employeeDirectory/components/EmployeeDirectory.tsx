import * as React from 'react';
import styles from './EmployeeDirectory.module.scss';
import { MSGraphClient } from '@microsoft/sp-http';
import 'office-ui-fabric-react/dist/css/fabric.css';
import { Icon } from 'office-ui-fabric-react/lib/Icon';
import { graphfi, GraphFI, SPFx } from "@pnp/graph";
import "@pnp/graph/users";
import { WebPartContext } from '@microsoft/sp-webpart-base';
interface IUserCard {
  displayName: string;
  email: string;
  jobTitle: string;
  mobilePhone: string;
  officeLocation: string;
  businessPhones: string[],
  id: string,
  department: string
  // Add other user properties as needed
}

interface IUserListProps {
  graphClient?: MSGraphClient;
  context?: WebPartContext;
}

interface IUserListState {
  users: IUserCard[];
  filterLetter: string;
}

export default class EmployeeDirectory extends React.Component<IUserListProps, IUserListState> {
  private _graph: GraphFI;
  constructor(props: IUserListProps) {
    super(props);
    this.state = {
      users: [],
      filterLetter: ''
    };
  }
  public componentDidMount(): void {
    this._loadUserData();
  }

  private async _loadUserData(): Promise<void> {
    const { graphClient } = this.props;
    try {

      this._graph = graphfi().using(SPFx(this.props.context));
      let allUsers = [];//await this._graph.users();
      let allDepartment = [];
      let users = await this._graph.users.select('department,property,id,mobilePhone,mail,businessPhones,displayName,jobTitle,photo').filter("userType eq 'Member' and userType ne 'Guest' and mail ne null").top(999).paged();  // and mail ne null and userPrincipalName ne null
      allUsers.push(...users.value);
      while (users.hasNext) {
        users = await users.next();
        allUsers.push(...users.value);
      }
      const result: any = allUsers;
      if (result.length > 0) {
        console.log(result);
        const users: IUserCard[] = result.map((user: any) => (
          {
            displayName: user.displayName,
            email: user.mail,
            jobTitle: user.jobTitle,
            mobilePhone: user.mobilePhone,
            officeLocation: user.officeLocation,
            id: user.id,
            businessPhones: user.businessPhones,
            department: user.department
          }
        ));

        this.setState({ users });
      }
    } catch (error) {
      console.error('Error fetching users:', error);
    }
  }
  private _filterUsersByLetter(letter: string): void {
    if (letter == 'All') {
      letter = null;
    }
    this.setState({ filterLetter: letter });
  }

  private _renderUserCard(user: IUserCard): JSX.Element | null {
    const { displayName, email, jobTitle, mobilePhone, officeLocation, id, businessPhones, department } = user;
    const teamsLink = id ? `https://teams.microsoft.com/l/chat/0/0?users=${id}` : 'N/A';
    const mailLink = email ? `mailto:${email}` : '';
    let strBusinessPhones = businessPhones.length > 0 ? businessPhones.join() : '';
    return (
      <div key={email} className={styles['userCard']}>
        <img style={{ background: this._getRandomColor() }} src={`/_layouts/15/userphoto.aspx?size=M&UserName=${email}`} alt={displayName} />
        <div className={styles.userInfo}>
          <h3>{displayName}</h3>
          <p  title={jobTitle} >{jobTitle}</p>
          {
            (mobilePhone) ?
              <p><Icon iconName="CellPhone" /><span>{mobilePhone}</span></p>
              :
              <></>
          }
          {
            (strBusinessPhones !== "") ?
              <p><Icon iconName="Phone" /><span>{strBusinessPhones}</span></p>
              :
              <></>
          }
          <p><Icon iconName="Mail" /><a title={email} href={mailLink}>{email}</a></p>
          <p>
            <a href={teamsLink} target="_blank"><Icon iconName="TeamsLogo" /></a>
          </p>
        </div>
      </div>
    );
  }

  private _getRandomColor(): string {
    const letters = '0123456789ABCDEF';
    let color = '#';
    for (let i = 0; i < 6; i++) {
      color += letters[Math.floor(Math.random() * 16)];
    }
    return color;
  }
  private _renderAlphabetFilter(): JSX.Element {
    const alphabets: string[] = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');
    alphabets.unshift('All');
    return (
      <div className={styles['userList']}>
        {alphabets.map((letter: string) => (
          <span key={letter} onClick={() => this._filterUsersByLetter(letter)}>
            {letter}
          </span>
        ))}
      </div>
    );
  }
  public render(): React.ReactElement<IUserListProps> {
    const { users, filterLetter } = this.state;
    const filteredUsers = filterLetter
      ? users.filter((user) => user.displayName.toUpperCase().startsWith(filterLetter))
      : users;

    return (
      <div className={styles['user-list-container']}>
        <div className="ms-Grid"><h3>Employee Directory </h3></div>
        {this._renderAlphabetFilter()}
        <div className={styles['userCards']}>
          {filteredUsers.map((user) => this._renderUserCard(user))}
        </div>
      </div>
    );
  }
}
