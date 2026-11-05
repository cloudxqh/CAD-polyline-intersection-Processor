program fieldr_batch
  use iso_fortran_env, only: iostat_end, real64
  implicit none
  integer :: np, ne, nj, u, listing, ios, rc, i, j, k, e, g, label, material, count, failed, csv
  integer, allocatable :: nodes(:,:), selected(:)
  real, allocatable :: xyz(:,:), field(:,:), weight(:,:)
  logical, allocatable :: first_zone(:,:)
  real :: gp(3), signs(3,8), shape(8,8), deriv(8,3,8), jac(3,3), xy(2), a(3)
  real(real64), allocatable :: boundary(:,:)
  integer :: vertex_count
  character(256) :: name, suffix
  character(64) :: listfile
  character(512) :: message
  character(256), allocatable :: names(:)
  integer :: stamp, attempt, total
  character(*), parameter :: summary = 'TUIJI_SUMMARY.csv'

  call open_input('COP3_2.TXT')
  read(u,*) np
  allocate(xyz(3,np), field(4,np))
  do i = 1, np
    read(u,*) label, xyz(:,i)
  end do
  close(u)

  call open_input('IEN3_2.TXT')
  read(u,*) ne
  allocate(nodes(8,ne), weight(8,ne), first_zone(8,ne))
  do e = 1, ne
    read(u,*) label, nodes(:,e), material
  end do
  close(u)
  if (any(nodes < 1) .or. any(nodes > np)) error stop 'Invalid IEN3_2 node index'

  call open_input('JGM_D.TXT')
  read(u,*) nj
  allocate(selected(nj))
  read(u,*) selected
  close(u)
  if (any(selected < 1) .or. any(selected > np)) error stop 'Invalid JGM_D node index'

  ! Boundary header: vertex count, followed by an optional BLN flag.
  call open_input('VTL1_BOUNDARY.TXT')
  read(u,*,iostat=ios) vertex_count
  if (ios /= 0) error stop 'Invalid VTL1 boundary header'
  if (vertex_count < 3) error stop 'VTL1 boundary needs at least three vertices'
  allocate(boundary(2,vertex_count))
  do i = 1, vertex_count
    read(u,*,iostat=ios) boundary(:,i)
    if (ios /= 0) error stop 'Invalid or missing VTL1 boundary vertex'
  end do
  close(u)
  if (all(abs(boundary(:,1)-boundary(:,vertex_count)) <= 1.0e-9_real64)) vertex_count = vertex_count - 1
  if (vertex_count < 3) error stop 'VTL1 boundary needs at least three vertices'

  ! Keep the original node and Gauss point order.
  do i = 1, 8
    signs(:,i) = [(-1)**i, (-1)**((i+1)/2), (-1)**((i+3)/4)]
  end do
  do g = 1, 8
    gp = -signs(:,g) * (sqrt(3.0)/3.0)
    do i = 1, 8
      a = 1.0 + signs(:,i)*gp
      shape(i,g) = a(1)*a(2)*a(3)/8.0
      deriv(i,:,g) = [signs(1,i)*a(2)*a(3), signs(2,i)*a(3)*a(1), signs(3,i)*a(1)*a(2)]/8.0
    end do
  end do
  do e = 1, ne
    do g = 1, 8
      jac = 0.0
      xy = 0.0
      do i = 1, 8
        label = nodes(i,e)
        xy = xy + shape(i,g)*xyz(1:2,label)
        do j = 1, 3
          do k = 1, 3
            jac(j,k) = jac(j,k) + deriv(i,j,g)*xyz(k,label)
          end do
        end do
      end do
      first_zone(g,e) = in_boundary(real(xy,real64))
      ! Chack_v uses the signed determinant without clipping.
      weight(g,e) = jac(1,1)*jac(2,2)*jac(3,3) + jac(2,1)*jac(3,2)*jac(1,3) &
                  + jac(3,1)*jac(2,3)*jac(1,2) - jac(1,3)*jac(2,2)*jac(3,1) &
                  - jac(2,3)*jac(3,2)*jac(1,1) - jac(3,3)*jac(2,1)*jac(1,2)
    end do
  end do

  ! Reserve a unique file so a stale listing cannot block a later run.
  call system_clock(stamp)
  do attempt = 1, 100
    write(listfile,'(A,I0,A,I0,A)') 'fieldr_batch_listing_', stamp, '_', attempt, '.tmp'
    open(newunit=listing,file=listfile,status='new',iostat=ios,iomsg=message)
    if (ios == 0) exit
    if (attempt == 100) call file_error(listfile,message)
  end do
  close(listing)
  call execute_command_line('cmd.exe /d /c dir /b /a:-d FIELDR_*.TXT > '//trim(listfile)//' 2>nul', &
                            exitstat=rc,cmdstat=ios,cmdmsg=message)
  open(newunit=listing,file=listfile,status='old',iostat=i,iomsg=message)
  if (i /= 0) call file_error(listfile,message)
  if (ios /= 0) then
    close(listing,status='delete')
    error stop 'Cannot run Windows directory listing'
  end if
  total = 0
  do
    read(listing,'(A)',iostat=ios,iomsg=message) name
    if (ios == iostat_end) exit
    if (ios /= 0) then
      close(listing,status='delete')
      call file_error(listfile,message)
    end if
    total = total + 1
  end do
  if (total == 0 .or. rc /= 0) then
    close(listing,status='delete')
    error stop 'Cannot list FIELDR_n.TXT files. Check the current data directory.'
  end if
  allocate(names(total))
  rewind(listing)
  do i = 1, total
    read(listing,'(A)',iostat=ios,iomsg=message) names(i)
    if (ios /= 0) then
      close(listing,status='delete')
      call file_error(listfile,message)
    end if
  end do
  ! Clean up before opening any outputs, including a potentially locked CSV.
  close(listing,status='delete',iostat=ios,iomsg=message)
  if (ios /= 0) call file_error(listfile,message)

  open(newunit=csv,file=summary,status='replace',action='write',iostat=ios,iomsg=message)
  if (ios /= 0) call file_error(summary,trim(message)//'. Close the CSV in Excel if it is open.')
  write(csv,'(A)',iostat=ios,iomsg=message) 'n,T,VTL1,VTL2'
  if (ios /= 0) call file_error(summary,message)
  count = 0
  failed = 0
  do i = 1, total
    name = names(i)
    if (len_trim(name) < 12) cycle
    suffix = name(8:len_trim(name)-4)
    if (verify(trim(suffix),'0123456789') /= 0) cycle
    count = count + 1
    call process_field(trim(name),trim(suffix),rc)
    if (rc /= 0) then
      failed = failed + 1
      print '(A)', 'Failed: '//trim(name)//': '//trim(message)
    end if
  end do
  close(csv,iostat=ios,iomsg=message)
  if (ios /= 0) call file_error(summary,message)
  print '(A,I0,A,I0)', 'Processed: ', count-failed, ', failed: ', failed
  if (count == 0) error stop 'No FIELDR_n.TXT files found'
  if (failed /= 0) stop 1

contains

  logical function in_boundary(point) result(inside)
    real(real64), intent(in) :: point(2)
    real(real64), parameter :: tolerance = 1.0e-6_real64
    real(real64) :: start(2), edge(2), offset(2), length, cross, projection
    integer :: v, previous

    inside = .false.
    previous = vertex_count
    do v = 1, vertex_count
      start = boundary(:,previous)
      edge = boundary(:,v) - start
      previous = v
      length = norm2(edge)
      if (length <= tolerance) cycle

      ! Include points on the edge, then count crossings of a ray to the right.
      offset = point - start
      cross = edge(1)*offset(2) - edge(2)*offset(1)
      projection = dot_product(offset,edge)/length
      if (abs(cross) <= tolerance*length .and. &
          projection >= -tolerance .and. projection <= length+tolerance) then
        inside = .true.
        return
      end if
      if ((start(2) > point(2)) .neqv. (boundary(2,v) > point(2))) then
        if (cross/edge(2) > 0.0_real64) inside = .not. inside
      end if
    end do
  end function

  subroutine file_error(path,detail)
    character(*), intent(in) :: path, detail
    print '(A)', 'File error: '//trim(path)//': '//trim(detail)
    error stop 1
  end subroutine

  subroutine open_input(path)
    character(*), intent(in) :: path
    integer :: status
    open(newunit=u,file=path,status='old',action='read',iostat=status,iomsg=message)
    if (status /= 0) call file_error(path,trim(message)//'. Check the current data directory.')
  end subroutine

  subroutine process_field(path,number,status)
    character(*), intent(in) :: path, number
    integer, intent(out) :: status
    integer :: n, row, id, node, element, point, m, peak, wet, output_f, output_v, time_start
    character(1024) :: header
    character(15) :: t_text, vtl1_text, vtl2_text
    real :: time
    real :: unused_xyz(3), head, hpg, vtl1, vtl2, speed, peak_speed, speed_sum
    message = 'Invalid field header or node data'
    open(newunit=u,file=path,status='old',action='read',iostat=status,iomsg=message)
    if (status /= 0) return
    read(u,'(A)',iostat=status) header
    if (status == 0) read(header,*,iostat=status) n
    if (status == 0) then
      time_start = index(header,'T=',back=.true.)
      if (time_start > 0 .and. index(header,'NOIT=',back=.true.) /= time_start-3) then
        read(header(time_start+2:),*,iostat=status) time
      else
        ! The initial field uses a bare node count, step number and time.
        read(header,*,iostat=status) n, id, time
      end if
    end if
    if (status == 0) then
      if (n /= np) then
        status = 1
        write(message,'(A,I0,A,I0)') 'Node count ', n, ' does not match mesh node count ', np
      end if
    end if
    if (status == 0) then
      do row = 1, np
        read(u,*,iostat=status) id, unused_xyz, field(:,row)
        if (status /= 0) exit
      end do
    end if
    close(u)
    if (status /= 0) return

    vtl1 = 0.0
    vtl2 = 0.0
    do element = 1, ne
      do point = 1, 8
        hpg = 0.0
        do m = 1, 8
          hpg = hpg + shape(m,point)*field(4,nodes(m,element))
        end do
        if (hpg >= 0.0) then
          if (first_zone(point,element)) then
            vtl1 = vtl1 + weight(point,element)
          else
            vtl2 = vtl2 + weight(point,element)
          end if
        end if
      end do
    end do

    open(newunit=output_f,file='F_'//number//'.TXT',status='replace',action='write',iostat=status,iomsg=message)
    if (status /= 0) return
    write(output_f,'(I8)',iostat=status,iomsg=message) nj
    do row = 1, nj
      if (status /= 0) exit
      node = selected(row)
      head = max(0.0,field(4,node)) + xyz(3,node)
      write(output_f,'(3X,I8,5(2X,F15.5))',iostat=status,iomsg=message) row, xyz(:,node), field(4,node), head
    end do
    call close_output(output_f,status)
    if (status /= 0) return

    open(newunit=output_v,file='TUIJI_'//number//'.TXT',status='replace',action='write',iostat=status,iomsg=message)
    if (status /= 0) return
    write(output_v,'(3X,A,E15.3,5X,A,E15.3)',iostat=status,iomsg=message) 'VTL1=', vtl1, 'VTL2=', vtl2
    call close_output(output_v,status)
    if (status /= 0) return

    write(t_text,'(E15.5)') time
    write(vtl1_text,'(E15.3)') vtl1
    write(vtl2_text,'(E15.3)') vtl2
    write(csv,'(A)',iostat=ios,iomsg=message) number//','//trim(adjustl(t_text))//','// &
                     trim(adjustl(vtl1_text))//','//trim(adjustl(vtl2_text))
    if (ios /= 0) call file_error(summary,message)

    peak = 0
    wet = 0
    peak_speed = 0.0
    speed_sum = 0.0
    do row = 1, np
      if (field(4,row) >= 0.0 .and. xyz(2,row) > 0.0) then
        speed = sqrt(sum(field(1:3,row)**2))
        wet = wet + 1
        speed_sum = speed_sum + speed
        if (peak == 0 .or. speed > peak_speed) then
          peak = row
          peak_speed = speed
        end if
      end if
    end do
    print '(A)', path
    if (wet > 0) then
      print '(3X,A,I8,3X,A,F15.3,3X,A,3F12.3)', 'NOJ=', peak, 'VMX=', peak_speed, 'XJ=', xyz(:,peak)
      print '(3X,A,E15.5)', 'VICPZ=', speed_sum/wet
    else
      print '(A)', '   No nodes satisfy the velocity statistics criteria.'
    end if
  end subroutine

  subroutine close_output(unit,status)
    integer, intent(in) :: unit
    integer, intent(inout) :: status
    integer :: close_status
    close(unit,iostat=close_status,iomsg=message)
    if (status == 0) status = close_status
  end subroutine
end program


