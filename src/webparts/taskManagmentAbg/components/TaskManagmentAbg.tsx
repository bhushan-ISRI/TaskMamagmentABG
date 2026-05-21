import * as React from 'react';
import './TaskManagmentAbg.module.scss';
import type { ITaskManagmentAbgProps } from './ITaskManagmentAbgProps';
import { HashRouter, Switch, Route } from 'react-router-dom';
import { ActionMasterForm } from './Pages/ActionMaster';
import { ExcelUploadForm } from './Pages/UploadExcel';
import ActionView from './Pages/FormPAges/TMActionViewForm';
import GenericTaskView from './Pages/FormPAges/TMViewForm';
// import EvidenceEditForm from './Pages/TabsInActionMaster/FormPAges/TMEditForm';
import TaskManagementForm from './Pages/FormPAges/TMEditForm';
import TaskManagementAttachments from './Pages/FormPAges/AttachmentViewForm';
import { ActionOwnerForm } from './Pages/ActionOwner';
import { TaskOwnerDashboard } from './Pages/TaskOwner';
import TaskManagement from './Pages/MainLandingPage';
import ActionOwnereditRequestForm from '../components/Pages/ActionOwnerPages/ActionOwnerAssignTask'
import TaskEditForm from './Pages/FormPAges/GenericTaskEditForm';
import AddAction from './Pages/FormPAges/AddAction';
// import { ActionOwnerDashboard } from './Pages/ActionOwnerPages/NotAssignTaskowner';

export default class TaskManagmentAbg extends React.Component<ITaskManagmentAbgProps> {
  public render(): React.ReactElement<ITaskManagmentAbgProps> {

    return (
      <section>
        <div>
          <HashRouter>
            <Switch>          
              <Route 
                 
                path="/ExcelUploadForm" 
                render={() => <ExcelUploadForm {...this.props} />} 
              />
              <Route 
                 
                path="/TMActionViewForm/:TaskActionID" 
                render={() => <ActionView {...this.props} />} 
              />
               <Route 
                 
                path="/TMViewForm/:TMViewID" 
                render={() => <GenericTaskView {...this.props} />} 
              />
              <Route 
                 
                path="/TMEditForm/:TaskID" 
                render={() => <TaskManagementForm {...this.props} />} 
              />
                <Route 
                 
                path="/TaskManagmentViewAttachment/:TaskID" 
                render={() => <TaskManagementAttachments {...this.props} />} 
              />
               <Route 
                // exact={true} 
                path="/ActionMaster" 
                render={() => <ActionMasterForm {...this.props} />} 
              />
               <Route 
                // exact={true} 
                path="/TaskOwner" 
                render={() => <TaskOwnerDashboard {...this.props} />} 
              />
              {/* <Route 
                // exact={true} 
                path="/NotAssignNA" 
                render={() => <ActionOwnerDashboard {...this.props} />} 
              /> */}
              <Route 
                //  exact={true} 
                path="/ActionOwner" 
                render={() => <ActionOwnerForm {...this.props} />} 
              />
               <Route 
                //  exact={true} 
                path="/ActionOwnerEdit/:ItemId" 
                render={() => <ActionOwnereditRequestForm {...this.props} />} 
              />
               <Route 
                //  exact={true} 
                path="/TaskEditForm/:ItemId" 
                render={() => <TaskEditForm {...this.props} />} 
              />
              <Route 
                path="/AddAction" 
                render={() => <AddAction {...this.props} />} 
              />
              <Route 
                 exact={true} 
                path="/" 
                render={() => <TaskManagement {...this.props} />} 
              />
            </Switch>
          </HashRouter>
        </div>
      </section>
    );
  }
}
