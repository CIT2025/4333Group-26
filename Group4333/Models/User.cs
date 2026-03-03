using System;
using System.Collections.Generic;

namespace Group4333.Models;

public partial class User
{
    public string Role { get; set; } = null!;

    public string FullName { get; set; } = null!;

    public string Login { get; set; } = null!;

    public string Password { get; set; } = null!;
}
