import * as React from 'react';
import { IFeedbackProps } from './IFeedbackProps';
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/attachments";

interface IState {
  btn1Text: string;
  btn2Text: string;
  btn1Link: string;
  btn1Icon: string;
  btn2Icon: string;
  content: string;
}

export default class Feedback extends React.Component<IFeedbackProps, IState> {
  constructor(props: IFeedbackProps) {
    super(props);
    this.state = {
      btn1Text: '',
      btn2Text: '',
      btn1Link: '',
      btn1Icon: '',
      btn2Icon: '',
      content: ''
    };
  }

  public componentDidMount(): void {
    this.loadData();
  }

  private loadData = async (): Promise<void> => {
    try {
      const sp = spfi(this.props.siteUrl).using(SPFx(this.props.context));

      const titles = [
        'Sprint_Home_Feedback_Btn1_Title',
        'Sprint_Home_Feedback_Btn2_Title',
        'Sprint_Home_Feedback_Btn1_Link',
        'Sprint_Home_Feedback_Content'
      ];

      const items = await sp.web.lists
        .getByTitle("Configuration")
        .items
        .select("Title", "Value", "AttachmentFiles")
        .expand("AttachmentFiles")
        .filter(titles.map(t => `Title eq '${t}'`).join(" or "))
        ();

      const stateUpdate: Partial<IState> = {};

      items.forEach((item: any) => {
        const icon = item.AttachmentFiles?.[0]?.ServerRelativeUrl ?? '';
        switch(item.Title) {
          case 'Sprint_Home_Feedback_Btn1_Title':
            stateUpdate.btn1Text = item.Value;
            stateUpdate.btn1Icon = icon;
            break;
          case 'Sprint_Home_Feedback_Btn2_Title':
            stateUpdate.btn2Text = item.Value;
            stateUpdate.btn2Icon = icon;
            break;
          case 'Sprint_Home_Feedback_Btn1_Link':
            stateUpdate.btn1Link = item.Value;
            break;
          case 'Sprint_Home_Feedback_Content':
            stateUpdate.content = item.Value;
            break;
        }
      });

      this.setState(stateUpdate as IState);

    } catch (error) {
      console.error("Error loading Feedback configuration:", error);
    }
  }

  public render(): React.ReactElement<IFeedbackProps> {
    return (
      <div className="row mt-4 d-flex align-items-center gy-4">
        <div className="col-auto">
          <div className="row g-2">
            <div className="col-lg-auto col-12">
              <button
                className="btn btn-primary rounded-4 small text-start w-100"
                onClick={() => window.location.href = this.state.btn1Link}
              >
                {this.state.btn1Icon && <img src={this.state.btn1Icon} className="me-2" />}
                {this.state.btn1Text}
              </button>
            </div>
            <div className="col">
              <button className="btn btn-primary rounded-4 text-start small w-100">
                {this.state.btn2Icon && <img src={this.state.btn2Icon} className="me-2" />}
                {this.state.btn2Text}
              </button>
            </div>
          </div>
        </div>
        <div className="col">
          <div dangerouslySetInnerHTML={{ __html: this.state.content }} />
        </div>
      </div>
    );
  }
}
