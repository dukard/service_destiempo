using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.ServiceProcess;
using System.Text;

namespace service_destiempo
{
    public partial class sender : ServiceBase
    {
        public sender()
        {
            InitializeComponent();
            inicioagenda();
        }

        private void inicioagenda()
        {
            agenda obj_agenda = new agenda();
            obj_agenda.Start();
        }

        protected override void OnStart(string[] args)
        {
        }

        protected override void OnStop()
        {
        }
    }
}
