using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace DashBoarV2.USER
{
    public partial class Customers : Component
    {
        public Customers()
        {
            InitializeComponent();
        }

        public Customers(IContainer container)
        {
            container.Add(this);

            InitializeComponent();
        }
    }
}
